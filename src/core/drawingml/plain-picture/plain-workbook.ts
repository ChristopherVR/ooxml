/**
 * The workbook of a copied chart without what it says about the file and the person behind it.
 *
 * Excel writes its author, its title and the folder it was saved in into every workbook, and a
 * document library adds properties of its own as custom XML. Those go, and so do the accounts of the
 * people who commented, whose names stay with their comments. A workbook that names another file, or a
 * place on a device anywhere else, is refused.
 *
 * @module drawingml/plain-picture/plain-workbook
 */
import { parseRelationships, relationshipsPartFor, resolvePartPath } from '../../opc/relationships';
import { openZip } from '../../opc/zip-limits';
import { buildXml, parseXml, type XmlElement } from '../../xml/index';
import { bytesNamePath, isTransferLink, namesPath } from './private-traces';

/** Parts about the file: its properties, those of a document library, and the preview of it. */
const ABOUT = /^(?:docProps|docMetadata|customXml)\//iu;
/** What leads to other files, runs, or holds another file. */
const REFUSED =
	/^xl\/(?:externalLinks|embeddings|activeX|ctrlProps|queryTables|revisions|macrosheets|dialogsheets)\/|^xl\/connections\.xml$|vbaProject|\.vml$/iu;
const WORKBOOK = 'xl/workbook.xml';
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

/** Remove the entries of a list, which belongs to `part`, that lead to a part about the file. */
function forget(xml: string, entry: string, attribute: string, part = ''): string {
	const document = parseXml(xml);
	for (const node of elementsOf(document.documentElement, entry))
		if (ABOUT.test(resolvePartPath(part, node.getAttribute(attribute) ?? '')))
			node.parentNode?.removeChild(node);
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
const leadsToFile = (xml: string): boolean =>
	[...parseRelationships(xml).values()].some(
		({ type, mode, target }) =>
			REFUSED_TYPE.test(type) ||
			(mode === 'External' && !(type.endsWith('/hyperlink') && isTransferLink(target))),
	);

/** Remove the folder of the workbook, with the choice of markup that holds it alone, and who has it. */
function forgetFolder(xml: string): string {
	const document = parseXml(xml);
	for (const node of elementsOf(document.documentElement, 'absPath')) {
		const choices = elementsOf(document.documentElement, 'AlternateContent');
		const choice = choices.find((one) => elementsOf(one, 'absPath').includes(node));
		const gone = choice && elementsOf(choice, 'Choice').length === 1 ? choice : node;
		gone.parentNode?.removeChild(gone);
	}
	for (const node of elementsOf(document.documentElement, 'fileSharing'))
		node.parentNode?.removeChild(node);
	return buildXml(document);
}

const holdsTraces = (name: string, xml: string): boolean =>
	namesPath(xml) || (/\.rels$/iu.test(name) && leadsToFile(xml));

/** `bytes`, an .xlsx file, as another person may see them; `undefined` when they may not. */
export async function plainWorkbook(bytes: Uint8Array): Promise<Uint8Array | undefined> {
	const zip = await openZip(bytes, MAX_WORKBOOK);
	const names = Object.keys(zip.files);
	if (names.some((name) => REFUSED.test(name) || namesPath(name))) return undefined;
	for (const name of names) if (ABOUT.test(name)) zip.remove(name);
	const edit = async (name: string, change: (xml: string) => string): Promise<void> => {
		const xml = await zip.file(name)?.async('string');
		if (xml !== undefined) zip.file(name, change(xml));
	};
	await edit(relationshipsPartFor(''), (xml) => forget(xml, 'Relationship', 'Target'));
	await edit('[Content_Types].xml', (xml) => forget(xml, 'Override', 'PartName'));
	await edit(relationshipsPartFor(WORKBOOK), (xml) =>
		forget(xml, 'Relationship', 'Target', WORKBOOK),
	);
	await edit(WORKBOOK, forgetFolder);
	for (const name of names) {
		if (/^xl\/persons\//iu.test(name) && TEXT.test(name))
			await edit(name, (xml) => withElements(xml, 'person', forgetAccount));
		if (/^xl\/pivotCache\/[^/]*definition[^/]*\.xml$/iu.test(name))
			await edit(name, (xml) =>
				withElements(xml, 'pivotCacheDefinition', (cache) => cache.removeAttribute('refreshedBy')),
			);
	}
	for (const file of Object.values(zip.files)) {
		if (file.dir) continue;
		const found = TEXT.test(file.name)
			? holdsTraces(file.name, await file.async('string'))
			: bytesNamePath(await file.async('uint8array'));
		if (found) return undefined;
		// The time of the change is not of interest to others either.
		Object.assign(file, { date: new Date(Date.UTC(1980, 0, 1)), comment: null });
	}
	Object.assign(zip, { comment: undefined });
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
