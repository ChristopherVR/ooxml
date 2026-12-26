/**
 * The workbook of a copied chart without what it says about the file and the person behind it.
 *
 * Excel writes its author, its title and the folder it was saved in into every workbook. Those go. A
 * workbook that names another file, or a place on a device anywhere else, is refused.
 *
 * @module core/carried/plain-workbook
 */
import { relationshipsPartFor } from '../../../opc/relationships';
import { openZip } from '../../../opc/zip-limits';
import { buildXml, parseXml, type XmlElement } from '../../../xml/index';
import { bytesNamePath, namesPath } from './private-traces';

/** Parts about the file: its properties, and the preview picture of it. */
const ABOUT = /^(?:docProps\/|docMetadata\/)/iu;
/** What leads to other files, runs, or holds another file. */
const REFUSED =
	/^xl\/(?:externalLinks|embeddings|activeX|ctrlProps|queryTables|revisions)\/|^xl\/connections\.xml$|vbaProject|\.vml$/iu;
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

/** Remove the entries of a list that lead to a part about the file. */
function forget(xml: string, entry: string, attribute: string): string {
	const document = parseXml(xml);
	for (const node of elementsOf(document.documentElement, entry))
		if (ABOUT.test((node.getAttribute(attribute) ?? '').replace(/^\//u, '')))
			node.parentNode?.removeChild(node);
	return buildXml(document);
}

/** Remove the folder of the workbook, with the choice of markup that holds it alone. */
function forgetFolder(xml: string): string {
	const document = parseXml(xml);
	for (const node of elementsOf(document.documentElement, 'absPath')) {
		const choices = elementsOf(document.documentElement, 'AlternateContent');
		const choice = choices.find((one) => elementsOf(one, 'absPath').includes(node));
		const gone = choice && elementsOf(choice, 'Choice').length === 1 ? choice : node;
		gone.parentNode?.removeChild(gone);
	}
	return buildXml(document);
}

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
	await edit('xl/workbook.xml', forgetFolder);
	for (const file of Object.values(zip.files)) {
		if (file.dir) continue;
		const found = TEXT.test(file.name)
			? namesPath(await file.async('string'))
			: bytesNamePath(await file.async('uint8array'));
		if (found) return undefined;
		// The time of the change is not of interest to others either.
		Object.assign(file, { date: new Date(Date.UTC(1980, 0, 1)), comment: null });
	}
	Object.assign(zip, { comment: undefined });
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
