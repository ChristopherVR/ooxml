// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Reports precisely which imported features are unsupported, so parse.ts stays focused on
// building the document model. Never silently claims Word parity for anything listed here.
import type { Block, Paragraph } from './model';
import { hasSpecialBreak, isModeledBreak } from './breaks';
import { isElement, textContent, WORD_NS, type XmlDocument, type XmlElement } from './xml';

/** WordprocessingML elements the loader looks for anywhere in `document.xml`. */
const SCANNED = new Set([
	'body',
	'bookmarkEnd',
	'numPr',
	'altChunk',
	'fldSimple',
	'instrText',
	'fldChar',
	'moveFrom',
	'moveTo',
	'rPrChange',
	'pPrChange',
	'ffData',
	'tblPrChange',
	'trPrChange',
	'tcPrChange',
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
			['fldSimple', 'instrText', 'fldChar'],
			'Fields show the result Word last saved while editing; Print Layout recalculates PAGE, NUMPAGES, SECTIONPAGES, DATE and TIME, and tables of contents update from the References tab.',
		],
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
			['tblPrChange', 'trPrChange', 'tcPrChange'],
			'Table-structure tracked changes are preserved in the source XML but are not represented in the document model.',
		],
	];
	for (const [names, message] of features) if (hasAny(index, names)) warnings.push(message);
	if (all(index, 'instrText').some((el) => /HYPERLINK/i.test(textContent(el))))
		warnings.push(
			'Complex HYPERLINK field codes (w:fldChar/w:instrText) are preserved but not parsed as links; their result text edits as plain text.',
		);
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

/** Warnings derived from the parsed model: image kinds and bookmarks the model can't fully represent. */
export function imageAndBookmarkWarnings(blocks: Block[]): string[] {
	const warnings: string[] = [];
	let hasPicture = false;
	let hasAnchored = false;
	let hasModel3d = false;
	let hasOfficeObject = false;
	const unsupportedKinds = new Set<string>();
	let hasBookmarks = false;
	let hasLegacyInk = false;
	forEachParagraph(blocks, (paragraph) => {
		if (paragraph.bookmarks?.length) hasBookmarks = true;
		for (const run of paragraph.runs) {
			if (!run.image) continue;
			hasModel3d ||= run.image.payload?.kind === 'model3d';
			hasOfficeObject ||= run.image.payload?.kind === 'officePackage';
			if (run.image.unsupported) {
				// A SmartArt shown from its cached drawing gets its own, more precise warning.
				// Ink is drawn and edited on the Draw tab, so it is not a placeholder.
				if (run.image.legacyInk) hasLegacyInk = true;
				else if (run.image.diagram?.rendering !== 'cached-drawing' && !run.image.ink)
					unsupportedKinds.add(run.image.unsupported);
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
			'Inline pictures render from their original bytes and can be deleted or newly inserted; crop, artistic effects, and non-inline text wrapping are not reproduced.',
		);
	if (hasAnchored)
		warnings.push(
			'Floating pictures follow their text wrapping approximately (floated left or right, or on their own line); exact positions, vertical offsets and in-front/behind layering are not reproduced.',
		);
	if (hasModel3d)
		warnings.push(
			'3D models use their saved image in the browser. Open in Word to rotate or edit the model.',
		);
	if (hasOfficeObject)
		warnings.push('Embedded Office objects keep their files. Open in Word to activate the object.');
	if (unsupportedKinds.size)
		warnings.push(
			`${Array.from(unsupportedKinds).join(', ')} content is rendered as a labeled placeholder and is not editable.`,
		);
	if (hasBookmarks)
		warnings.push(
			'Bookmark names are read-only; editing a paragraph keeps its bookmarks at the same runs, and a bookmark that starts or ends inside the edited text then covers all of it.',
		);
	return warnings;
}
