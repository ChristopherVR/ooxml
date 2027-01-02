/**
 * The workbook of a copied chart without what it says about the file and the person behind it.
 *
 * Excel writes its author, its title and the folder it was saved in into every workbook, and a
 * document library adds properties of its own as custom XML. Those go, and so do the accounts of the
 * people who commented, whose names stay with their comments. A workbook that names another file, or a
 * place on a device anywhere else, is refused. One that is read with an allowance, as anybody can have
 * made it, also loses the formulas that fetch something (`workbook-formulas.ts`).
 *
 * @module drawingml/plain-picture/plain-workbook
 */
import {
	parseRelationshipsPart,
	relationshipsPartFor,
	resolvePartPath,
} from '../../opc/relationships';
import { declaredEntrySize, openZip } from '../../opc/zip-limits';
import { buildXml, isElement, parseXml, type XmlElement } from '../../xml/index';
import { Remover } from '../../xml/remover';
import { bytesNamePath, isTransferLink, namesPath } from './private-traces';
import { isMarkup, utf8Markup } from './utf8-markup';
import { withoutFetching } from './workbook-formulas';

/** Parts about the file: its properties, those of a document library, and the preview of it. */
const ABOUT = /^(?:docProps|docMetadata|customXml)\//iu;
/** What leads to other files, runs, or holds another file. */
const REFUSED =
	/^xl\/(?:externalLinks|embeddings|activeX|ctrlProps|queryTables|revisions|macrosheets|dialogsheets)\/|^xl\/connections\.xml$|vbaProject|\.vml$/iu;
const WORKBOOK = 'xl/workbook.xml';
/** The order of its formulas, which Excel finds again. */
const CALCULATION = /(?:^|\/)calcChain\.xml$/iu;
const MAX_FOLDERS = 8;
/** More than Excel declares in a part that is edited: writing an element looks through all of them. */
const MAX_NAMESPACES = 500;
const TEXT = /\.(?:xml|rels)$/iu;

const MAX_WORKBOOK = {
	maxInputBytes: 12 * 1024 * 1024,
	maxTotalBytes: 128 * 1024 * 1024,
	maxEntries: 2000,
	label: 'Chart workbook',
} as const;

const elementsOf = (parent: XmlElement, name: string): XmlElement[] =>
	(Array.from(parent.getElementsByTagName('*')) as XmlElement[]).filter(
		({ localName }) => localName === name,
	);

/** Remove the entries of a list, which belongs to `part`, that lead to a part like `gone`. */
function forget(xml: string, entry: string, attribute: string, part = '', gone = ABOUT): string {
	const document = parseXml(xml);
	const remover = new Remover();
	for (const node of elementsOf(document.documentElement, entry))
		if (gone.test(resolvePartPath(part, node.getAttribute(attribute) ?? ''))) remover.remove(node);
	return buildXml(document);
}

/** Change the elements `name`, the outermost one included. */
function withElements(xml: string, name: string, change: (node: XmlElement) => void): string {
	const { documentElement: root } = parseXml(xml);
	if (root.localName === name) change(root);
	elementsOf(root, name).forEach(change);
	return buildXml(root.ownerDocument!);
}

/** An account can be a mail address; without one Excel goes by the name. */
const forgetAccount = (person: XmlElement): void => {
	person.setAttribute('userId', person.getAttribute('displayName') ?? '');
	person.setAttribute('providerId', 'None');
};

/** What {@link REFUSED} are by their relationship, whatever the name of the part. */
const REFUSED_TYPE =
	/\/(?:externalLink\w*|connections|queryTable|oleObject|package|control\w*|ctrlProp|vbaProject|xl(?:Intl)?Macrosheet|dialogsheet|attachedToolbars)$/iu;

/** Whether a relationship leads out of the workbook to anything but a link to the web, or runs. */
function leadsToFile(xml: string): boolean {
	try {
		return parseRelationshipsPart(xml).some(({ type: named, mode, target }) => {
			const type = named.trim();
			return (
				REFUSED_TYPE.test(type) ||
				(mode === 'External' && !(type.endsWith('/hyperlink') && isTransferLink(target)))
			);
		});
	} catch {
		// Excel could read it in another way than this does.
		return true;
	}
}

/** The outermost element `name` around `node`, below the root of its part. */
function outermost(node: XmlElement, name: string): XmlElement | undefined {
	const { documentElement: root } = node.ownerDocument;
	let found: XmlElement | undefined;
	for (let up = node.parentNode; up && up !== root; up = up.parentNode)
		if (isElement(up) && up.localName === name) found = up;
	return found;
}

/** Remove the folder of the workbook, with the choice of markup that holds it alone, and who has it. */
function forgetFolder(xml: string): string {
	const document = parseXml(xml);
	const remover = new Remover();
	const folders = elementsOf(document.documentElement, 'absPath');
	if (folders.length > MAX_FOLDERS) throw new Error('A workbook in too many folders.');
	for (const node of folders) {
		const choice = outermost(node, 'AlternateContent');
		const gone = choice && elementsOf(choice, 'Choice').length === 1 ? choice : node;
		remover.remove(gone);
	}
	for (const node of elementsOf(document.documentElement, 'fileSharing')) remover.remove(node);
	return buildXml(document);
}

const holdsTraces = (name: string, xml: string): boolean =>
	namesPath(xml) || (/\.rels$/iu.test(name) && leadsToFile(xml));

/** What a workbook of somebody else may still take: it is used up by each of several. */
export interface WorkbookAllowance {
	/** Throws when `count` more bytes may not be unpacked. */
	unpack(count: number): void;
	/** Throws when `text`, which is about to be read as markup, has too much of it. */
	countMarks(text: string): void;
	/** The same for `text` that is only searched. */
	countEscapes(text: string): void;
}

/** `bytes`, an .xlsx file, as another person may see them; `undefined` when they may not. */
export async function plainWorkbook(
	bytes: Uint8Array,
	allowance?: WorkbookAllowance,
): Promise<Uint8Array | undefined> {
	const zip = await openZip(bytes, MAX_WORKBOOK);
	for (const entry of Object.values(zip.files)) allowance?.unpack(declaredEntrySize(entry));
	const names = Object.keys(zip.files);
	if (names.some((name) => REFUSED.test(name) || namesPath(name))) return undefined;
	for (const name of names) if (ABOUT.test(name)) zip.remove(name);
	const count = (xml: string): void => {
		allowance?.countMarks(xml);
		if (xml.split('xmlns').length > MAX_NAMESPACES) throw new Error('Too many namespaces.');
	};
	const edit = async (name: string, change: (xml: string) => string): Promise<void> => {
		const xml = await zip.file(name)?.async('string');
		if (xml === undefined) return;
		count(xml);
		zip.file(name, change(xml));
	};
	/** Takes the parts like `gone` out of the lists of them. */
	const unlist = async (gone?: RegExp): Promise<void> => {
		await edit('[Content_Types].xml', (xml) => forget(xml, 'Override', 'PartName', '', gone));
		await edit(relationshipsPartFor(WORKBOOK), (xml) =>
			forget(xml, 'Relationship', 'Target', WORKBOOK, gone),
		);
	};
	await edit(relationshipsPartFor(''), (xml) => forget(xml, 'Relationship', 'Target'));
	await unlist();
	await edit(WORKBOOK, forgetFolder);
	for (const name of names) {
		if (/^xl\/persons\//iu.test(name) && TEXT.test(name))
			await edit(name, (xml) => withElements(xml, 'person', forgetAccount));
		if (/^xl\/pivotCache\/[^/]*definition[^/]*\.xml$/iu.test(name))
			await edit(name, (xml) =>
				withElements(xml, 'pivotCacheDefinition', (cache) => cache.removeAttribute('refreshedBy')),
			);
	}
	let isFetching = false;
	for (const file of Object.values(zip.files)) {
		if (file.dir) continue;
		const packed = await file.async('uint8array');
		let text: string | undefined;
		// A part with the formulas of a sheet can have any name.
		if (TEXT.test(file.name) || isMarkup(packed)) {
			text = utf8Markup(packed);
			if (text === undefined) return undefined;
		}
		if (text !== undefined && /\.rels$/iu.test(file.name)) allowance?.countMarks(text);
		else if (text !== undefined && allowance) {
			allowance.countEscapes(text);
			const still = withoutFetching(text, count);
			if (still === undefined) return undefined;
			if (still !== text) {
				zip.file(file.name, still);
				isFetching = true;
			}
			text = still;
		}
		const found = text !== undefined ? holdsTraces(file.name, text) : bytesNamePath(packed);
		if (found) return undefined;
	}
	if (isFetching) {
		for (const name of names) if (CALCULATION.test(name)) zip.remove(name);
		await unlist(CALCULATION);
	}
	// The time of the change is not of interest to others either.
	for (const file of Object.values(zip.files))
		Object.assign(file, { date: new Date(Date.UTC(1980, 0, 1)), comment: null });
	Object.assign(zip, { comment: undefined });
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
