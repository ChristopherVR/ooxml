import { chosenPartIssues } from '../opc/merge-references';
import {
	mergeOpcSnapshots,
	type SnapshotMergeOptions,
	type SnapshotMergeResult,
} from '../opc/merge-snapshots';
import { offerChoices, type MergeChoices } from '../text/merge-overlap';
import { overlapNamer } from '../xml/merge-overlaps';
import { guardItems } from '../xml/merge-items';
import { mergeXmlThreeWay } from '../xml/merge-three-way';
import { decodeXmlPartText } from '../xml/decode';
import { NS } from '../xml/namespaces';
import { normalizeNamespaceUri } from '../xml/strict-namespace-map';
import { RPR_ORDER, SECTPR_ORDER } from './element-order';
import { wordOverlapRules, wordPartFaults } from './merge-overlap-rules';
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

const CHANGE = /^(?:ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|\w+Change)$/u;
const RANGE = /^(bookmark|moveFromRange|moveToRange|perm)(?:Start|End)$/u;
const attributeOf = (element: Element, name: string) =>
	element.getAttributeNodeNS(element.namespaceURI, name);

/** A paragraph's id, and the id and name of a range or a comment's place: one of each in a part. */
function uniqueNames(element: Element): string[] {
	if (!word(element)) return [];
	const names: string[] = [];
	const paragraph = element.getAttributeNS(WORD_2010, 'paraId');
	if (paragraph) names.push(`paragraph ${paragraph}`);
	if (/(?:Start|commentReference)$/u.test(element.localName))
		for (const name of ['id', 'name']) {
			const value = attributeOf(element, name)?.value.toLowerCase();
			if (value) names.push(`${element.localName} ${name} ${value}`);
		}
	return names;
}

/**
 * Gives tracked changes and ranges both versions numbered alike ids of their own. Nothing refers to
 * the id of a change, and only its end to that of a range; one whose end is not certain keeps it,
 * as a comment does, and the merge asks. Word's own bookmark for the last edit is kept once.
 */
function separateIds(root: Element): void {
	const used = new Set<string>();
	const changes = new Set<string>();
	const ranges = new Map<string, Element[]>();
	const marked = Array.from(root.getElementsByTagName('*')).filter(
		(element) => word(element) && attributeOf(element, 'id'),
	);
	for (const element of marked) used.add(attributeOf(element, 'id')!.value);
	let next = 0;
	const free = () => {
		while (used.has(String(next))) next++;
		used.add(String(next));
		return String(next);
	};
	for (const element of marked) {
		const id = attributeOf(element, 'id')!;
		if (CHANGE.test(element.localName)) {
			if (changes.has(id.value)) id.value = free();
			changes.add(id.value);
		}
		const kind = RANGE.exec(element.localName)?.[1];
		if (kind)
			ranges.set(`${kind} ${id.value}`, [...(ranges.get(`${kind} ${id.value}`) ?? []), element]);
	}
	let edits = 0;
	for (const marks of ranges.values()) {
		if (
			marks.length % 2 ||
			marks.some((mark, i) => mark.localName.endsWith('End') !== (i % 2 === 1))
		)
			continue;
		for (let i = 0; i < marks.length; i += 2) {
			const pair = marks.slice(i, i + 2);
			if (attributeOf(pair[0]!, 'name')?.value.toLowerCase() === '_goback' && edits++)
				for (const mark of pair) mark.parentNode?.removeChild(mark);
			else if (i) {
				const id = free();
				for (const mark of pair) attributeOf(mark, 'id')!.value = id;
			}
		}
	}
}

/**
 * Three-way merge of independent edits to native DOCX snapshots with a common base. This reads
 * source XML rather than reconstructing a document model, so unsupported one-sided parts survive.
 * Ambiguous structure, overlapping text edits and opaque same-part conflicts remain unresolved.
 * An unresolved result whose every overlap is in a paragraph, a style or another item that can be
 * taken whole from one version lists them; pass `choices` for all of them to settle it.
 * This does not synthesize the Yjs operation history absent from independently saved packages.
 */
export function mergeDocxSnapshots(
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	options: SnapshotMergeOptions = {},
): Promise<SnapshotMergeResult> {
	return offerChoices((choices) => mergeOnce(base, local, remote, choices), options.choices);
}

function mergeOnce(
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	choices: MergeChoices | undefined,
): Promise<SnapshotMergeResult> {
	return mergeOpcSnapshots(base, local, remote, {
		checkChosen: (packages) =>
			chosenPartIssues(
				packages,
				// A note, comment or style left out may still be named by any text.
				Object.keys(packages[3].files).filter((path) => TEXT_PART.test(path)),
				wordPartFaults,
			),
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
					settle: separateIds,
					childOrder,
					propertyGroup: (element) =>
						word(element) &&
						element.localName !== 'sectPr' &&
						propertyOrders.has(element.localName),
					allowPositional: (parent) => word(parent) && POSITIONAL.has(parent.localName),
					guardItems,
					nameOverlaps: overlapNamer(input.path, wordOverlapRules(input.path), choices),
					allowResize: (_parent, child) =>
						word(child) && (child.localName === 'p' || child.localName === 'r'),
					allowText: (element) =>
						(word(element) || normalizeNamespaceUri(element.namespaceURI ?? '') === NS.a) &&
						element.localName === 't',
				},
			);
			if (result.status === 'merged') {
				const { xml, ...rest } = result;
				return { ...rest, bytes: new TextEncoder().encode(xml) };
			}
			return { ...result, issues: result.issues.map((issue) => `${input.path}: ${issue}`) };
		},
	});
}
