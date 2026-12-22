import { mergeOpcSnapshots, type SnapshotMergeResult } from '../opc/merge-snapshots';
import { mergeXmlThreeWay } from '../xml/merge-three-way';
import { decodeXmlPartText } from '../xml/decode';
import { NS } from '../xml/namespaces';
import { normalizeNamespaceUri } from '../xml/strict-namespace-map';
import { RPR_ORDER, SECTPR_ORDER } from './element-order';
import { PPR_ORDER } from './tab-stops';
import { CELL_BORDER_ORDER, CELL_ORDER, ROW_ORDER, TABLE_ORDER } from './write-table-properties';

const WORD_2010 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const TEXT_PART =
	/^word\/(?:document|header\d*|footer\d*|footnotes|endnotes|comments|styles)\.xml$/u;
const POSITIONAL = new Set([
	'body',
	'p',
	'r',
	'hyperlink',
	'sdtContent',
	'tbl',
	'tr',
	'tc',
	'hdr',
	'ftr',
	'footnote',
	'endnote',
	'comment',
	'txbxContent',
]);
const propertyOrders = new Map<string, readonly (string | readonly string[])[]>([
	['rPr', RPR_ORDER],
	['pPr', PPR_ORDER],
	['sectPr', SECTPR_ORDER],
	['tblPr', TABLE_ORDER],
	['trPr', ROW_ORDER],
	['tcPr', CELL_ORDER],
	['tcBorders', CELL_BORDER_ORDER],
]);
const word = (node: Element) => normalizeNamespaceUri(node.namespaceURI ?? '') === NS.w;

function childOrder(element: Element, parent: Element): number | undefined {
	if (!word(element) || !word(parent)) return;
	const index = propertyOrders.get(parent.localName)?.indexOf(element.localName);
	return index !== undefined && index >= 0 ? index : undefined;
}
const IDS: Readonly<Record<string, string>> = {
	comment: 'id',
	footnote: 'id',
	endnote: 'id',
	style: 'styleId',
};

function keyElement(element: Element): string | undefined {
	if (!word(element)) return undefined;
	if (element.localName === 'p') {
		const id = element.getAttributeNS(WORD_2010, 'paraId');
		return id ? `paragraph:${id}` : undefined;
	}
	const attribute = Object.hasOwn(IDS, element.localName) ? IDS[element.localName] : undefined;
	if (!attribute) return undefined;
	const id = element.getAttributeNS(element.namespaceURI, attribute);
	return id ? `${element.localName}:${id}` : undefined;
}

const CHANGES = new Set(['ins', 'del', 'moveFrom', 'moveTo']);

/** A bookmark's id and name, and the id of a tracked change: one of each in a part. */
function uniqueNames(element: Element): string[] {
	if (!word(element)) return [];
	const read = (name: string) => element.getAttributeNS(element.namespaceURI, name);
	const id = read('id');
	if (element.localName === 'bookmarkStart') {
		const name = read('name')?.toLowerCase();
		return [...(id ? [`bookmark id ${id}`] : []), ...(name ? [`bookmark ${name}`] : [])];
	}
	const change = CHANGES.has(element.localName) || element.localName.endsWith('Change');
	return change && id ? [`change id ${id}`] : [];
}

/**
 * Three-way merge of independent edits to native DOCX snapshots with a common base. This reads
 * source XML rather than reconstructing a document model, so unsupported one-sided parts survive.
 * Ambiguous structure, overlapping text edits and opaque same-part conflicts remain unresolved.
 * This does not synthesize the Yjs operation history absent from independently saved packages.
 */
export function mergeDocxSnapshots(
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
): Promise<SnapshotMergeResult> {
	return mergeOpcSnapshots(base, local, remote, {
		async mergePart(input) {
			if (!TEXT_PART.test(input.path) || !input.base || !input.local || !input.remote)
				return {
					status: 'unresolved',
					issues: [`Concurrent unsupported DOCX part: ${input.path}`],
				};
			const result = mergeXmlThreeWay(
				decodeXmlPartText(input.base, true),
				decodeXmlPartText(input.local, true),
				decodeXmlPartText(input.remote, true),
				{
					keyElement,
					uniqueNames,
					childOrder,
					propertyGroup: (element) =>
						word(element) &&
						element.localName !== 'sectPr' &&
						propertyOrders.has(element.localName),
					allowPositional: (parent) => word(parent) && POSITIONAL.has(parent.localName),
					allowResize: (_parent, child) =>
						word(child) && (child.localName === 'p' || child.localName === 'r'),
					allowText: (element) =>
						(word(element) || normalizeNamespaceUri(element.namespaceURI ?? '') === NS.a) &&
						element.localName === 't',
				},
			);
			return result.status === 'merged'
				? { status: 'merged', bytes: new TextEncoder().encode(result.xml) }
				: { status: 'unresolved', issues: result.issues.map((issue) => `${input.path}: ${issue}`) };
		},
	});
}
