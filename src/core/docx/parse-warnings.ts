// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Reports precisely which imported features are unsupported, so parse.ts stays focused on
// building the document model. Never silently claims Word parity for anything listed here.
import type { Block, Paragraph } from './model';
import { hasSpecialBreak, isModeledBreak } from './breaks';
import { placeholderDrawingKind } from './placeholder-drawing';
import { isElement, WORD_NS, type XmlDocument, type XmlElement } from './xml';

/** WordprocessingML elements the loader looks for anywhere in `document.xml`. */
const SCANNED = new Set([
	'body',
	'bookmarkStart',
	'bookmarkEnd',
	'numPr',
	'altChunk',
	'moveFrom',
	'moveTo',
	'rPrChange',
	'pPrChange',
	'ffData',
	'tblPrChange',
	'trPrChange',
	'tcPrChange',
	'tblGridChange',
	'cellIns',
	'cellDel',
	'cellMerge',
	'smartTag',
	'customXml',
	'br',
	'cr',
]);

/** The scanned elements of a document, by local name, in document order. */
export type WordElementIndex = ReadonlyMap<string, readonly XmlElement[]>;

/** One walk of `document` collecting every element the load needs to find by name. */
export function indexWordElements(document: XmlDocument): WordElementIndex {
	const found = new Map<string, XmlElement[]>();
	const root = document.documentElement;
	if (!root) return found;
	// Iterative, so a deep document cannot overflow the stack; children are visited in order.
	const stack: XmlElement[] = [root];
	while (stack.length) {
		const element = stack.pop()!;
		if (element.namespaceURI === WORD_NS && SCANNED.has(element.localName)) {
			const list = found.get(element.localName);
			if (list) list.push(element);
			else found.set(element.localName, [element]);
		}
		const children = element.childNodes;
		for (let index = children.length - 1; index >= 0; index--) {
			const child = children[index];
			if (child && isElement(child)) stack.push(child);
		}
	}
	return found;
}

const hasAny = (index: WordElementIndex, names: string[]): boolean =>
	names.some((name) => index.has(name));
const all = (index: WordElementIndex, name: string): readonly XmlElement[] => index.get(name) ?? [];

/** Whether the element sits inside a paragraph rather than around paragraphs or tables. */
function insideParagraph(element: XmlElement): boolean {
	for (let node = element.parentNode; node; node = node.parentNode) {
		const local = (node as XmlElement).localName;
		if (local === 'p') return true;
		if (['body', 'tc', 'tbl', 'hdr', 'ftr', 'footnote', 'endnote', 'txbxContent'].includes(local))
			return false;
	}
	return false;
}

/** Warnings derived from raw XML feature scans (features not represented in the model at all). */
export function warningsFor(index: WordElementIndex): string[] {
	const warnings: string[] = [];
	const features: [string[], string][] = [
		[['altChunk'], 'Embedded alternate-format content is not represented in the document model.'],
		[
			['moveFrom', 'moveTo'],
			'Moved text is linked by its move name: accepting or rejecting either side resolves both. Moves are shown and saved with their range markers.',
		],
		[
			['rPrChange'],
			'Formatting-change revisions retain their prior run-properties snapshots and support acceptance, rejection and Original display; supported run-formatting changes are recorded as new revisions, other formatting edits are not.',
		],
		[
			['pPrChange'],
			'Paragraph-formatting-change revisions retain their prior properties snapshots and support acceptance, rejection and Original display; pure paragraph-formatting changes are recorded as new revisions, and revised paragraph-mark merging is not shown yet.',
		],
		[
			['ffData'],
			'Legacy form fields (text, check box and drop-down) are filled, toggled and picked; their entry and exit macros, calculated results and number or date formats are not applied.',
		],
		[
			['tblPrChange', 'trPrChange', 'tcPrChange', 'tblGridChange'],
			'Tracked table, row and cell property changes are listed as one Formatted Table change per table and resolved by Accept All and Reject All; they are not marked in the editor or resolved one at a time, and formatting a table while tracking is not recorded.',
		],
		[
			['cellIns', 'cellDel', 'cellMerge'],
			'Tracked cell insertions, deletions and merges are kept as saved and keep their table as authored, but they are not shown or resolved.',
		],
	];
	for (const [names, message] of features) if (hasAny(index, names)) warnings.push(message);
	if (hasAny(index, ['smartTag']) || all(index, 'customXml').some(insideParagraph))
		warnings.push(
			'Smart tags and custom XML markup inside paragraphs are read as their text; an edit keeps the markup around text it leaves as it was and removes it from text it changes.',
		);
	const specialBreak =
		all(index, 'br').some((br) => hasSpecialBreak(br) && !isModeledBreak(br)) ||
		all(index, 'cr').some((cr) => cr.attributes.length > 0);
	if (specialBreak)
		warnings.push(
			'Some non-line breaks other than page and column breaks are not distinguished from line breaks in the document model; edits to paragraphs containing them are rejected to preserve the original XML.',
		);
	return warnings;
}

/** Visits every paragraph in document order, including those nested in table cells. */
export function forEachParagraph(blocks: Block[], visit: (paragraph: Paragraph) => void): void {
	for (const block of blocks) {
		if (block.type === 'paragraph') visit(block);
		else for (const row of block.rows) for (const cell of row) cell.paragraphs.forEach(visit);
	}
}

/** Warnings derived from the parsed model: image kinds the model can't fully represent. */
export function imageWarnings(blocks: Block[]): string[] {
	const warnings: string[] = [];
	let hasPicture = false;
	let hasAnchored = false;
	let hasModel3d = false;
	let hasOfficeObject = false;
	const unsupportedKinds = new Set<string>();
	let hasLegacyInk = false;
	forEachParagraph(blocks, (paragraph) => {
		for (const run of paragraph.runs) {
			if (!run.image) continue;
			hasModel3d ||= run.image.payload?.kind === 'model3d';
			hasOfficeObject ||= run.image.payload?.kind === 'officePackage';
			if (run.image.unsupported) {
				// Charts, SmartArt, shapes, groups, canvases and ink are drawn; only what nothing draws is a placeholder.
				if (run.image.legacyInk) hasLegacyInk = true;
				const kind = placeholderDrawingKind(run.image);
				if (kind) unsupportedKinds.add(kind);
			} else if (!run.image.payload) hasPicture = true;
			if (run.image.anchored) hasAnchored = true;
		}
	});
	if (hasLegacyInk)
		warnings.push(
			'Legacy ink (VML) is drawn from its outline and cannot be edited on the Draw tab; it is saved as it was read.',
		);
	if (hasPicture)
		warnings.push(
			'Inline pictures render from their original bytes, as floating ones and those in drawing groups and canvases do, with their crop, rotation, flips, border, colour adjustments, shadow, glow, soft edge and reflection; artistic effects show the rendering Word saved in the file. 3-D bevels and rotation are not drawn, and PDF export leaves out an inner shadow.',
		);
	if (hasAnchored)
		warnings.push(
			'Floating pictures follow their text wrapping approximately on the editing surface: they keep their horizontal position and their place in front of or behind the text, but text wraps around their box rather than a tight or through outline, and positions measured from the page assume the first page. Print Layout and PDF export place them exactly, though neither applies wp:simplePos positions or moves apart pictures that do not allow overlap.',
		);
	if (hasModel3d)
		warnings.push(
			'3D models use their saved image in the browser. Open in Word to rotate or edit the model.',
		);
	if (hasOfficeObject)
		warnings.push('Embedded Office objects keep their files. Open in Word to activate the object.');
	if (unsupportedKinds.size)
		warnings.push(
			`${Array.from(unsupportedKinds).join(', ')} content cannot be drawn and is shown as a labeled placeholder; it is saved unchanged.`,
		);
	return warnings;
}
