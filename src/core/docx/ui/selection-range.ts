// The editor selection as the automation tools address text: a paragraph id and a run index
// counted the way loading the saved file counts them, and an offset in that run's text. DOM-free.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { cellSourceBlocks } from '../cell-blocks';
import type { Block, DocumentModel, Paragraph, Table } from '../model';

/** A place in a paragraph, as `splitDocxRun`, `insertDocxField` and `findDocxText` give or take it. */
export interface DocxRunPosition {
	/** The paragraph's id as the file the editor saves is loaded: `p4`, or `t5-r0c0p1` in a table cell. */
	paragraphId: string;
	/** The run, in that paragraph's runs; the number of runs for the end of a paragraph without text. */
	runIndex: number;
	/** In the run's text, in UTF-16 code units: 0 is before its first character. */
	offset: number;
}

/** A body selection in automation positions. */
export interface DocxSelectionRange {
	/** The run holding the first selected character; for a caret, the run it follows (or the first). */
	start: DocxRunPosition;
	/** The run the selection ends in, `offset` just after its last selected character. */
	end: DocxRunPosition;
	/** The selected text, paragraphs joined by `\n`. */
	text: string;
}

interface BodyParagraph {
	paragraph: Paragraph;
	id: string;
}

const numbered = new WeakMap<readonly Block[], Map<string, BodyParagraph>>();

/**
 * The body paragraphs by their editor id, with the id loading the saved file gives each (the
 * parser numbers blocks by position: `p0`, `t1`, `t1-r0c0p0`, `t1-r0c0-nested0-r0c0p0`), so a
 * paragraph added or removed in the editor does not leave a stale id.
 */
function bodyParagraphs(blocks: readonly Block[]): Map<string, BodyParagraph> {
	const cached = numbered.get(blocks);
	if (cached) return cached;
	const found = new Map<string, BodyParagraph>();
	const table = (block: Table, id: string) =>
		block.rows.forEach((row, r) =>
			row.forEach((cell, c) => {
				const cellId = `${id}-r${r}c${c}`;
				cell.paragraphs.forEach((paragraph, p) =>
					found.set(paragraph.id, { paragraph, id: `${cellId}p${p}` }),
				);
				let nested = 0;
				for (const inner of cellSourceBlocks(cell))
					if (inner.type === 'table') table(inner, `${cellId}-nested${nested++}`);
			}),
		);
	blocks.forEach((block, index) =>
		block.type === 'table'
			? table(block, `t${index}`)
			: found.set(block.id, { paragraph: block, id: `p${index}` }),
	);
	numbered.set(blocks, found);
	return found;
}

/** Characters a node adds to its paragraph's run text: a line break is `\n`, markers and objects none. */
const textLength = (node: ProseMirrorNode): number =>
	node.isText ? node.text!.length : node.type.name === 'hardBreak' ? 1 : 0;

function position(
	doc: ProseMirrorNode,
	pos: number,
	paragraphs: Map<string, BodyParagraph>,
	end: boolean,
): DocxRunPosition | undefined {
	const $pos = doc.resolve(pos);
	const node = $pos.parent;
	const found = node.type.name === 'paragraph' && paragraphs.get(String(node.attrs.id ?? ''));
	if (!found) return undefined;
	let char = $pos.textOffset;
	for (let index = 0; index < $pos.index(); index++) char += textLength(node.child(index));
	const texts = found.paragraph.runs.map((run) => run.text);
	let total = 0;
	for (let index = 0; index < node.childCount; index++) total += textLength(node.child(index));
	// The editor paragraph and the model it saves disagree only while a conversion is pending.
	if (texts.join('').length !== total) return undefined;
	const starts: number[] = [];
	let at = 0;
	for (const text of texts) {
		starts.push(at);
		at += text.length;
	}
	// As `findDocxText` places a match: a start in the run holding the character, an end in the
	// run it closes; the other rule at the edges of the paragraph, and past its runs when it has no text.
	const holding = texts.findIndex(
		(text, i) => starts[i]! <= char && char < starts[i]! + text.length,
	);
	const closing = texts.findIndex(
		(text, i) => starts[i]! < char && char <= starts[i]! + text.length,
	);
	const runIndex = end ? (closing >= 0 ? closing : holding) : holding >= 0 ? holding : closing;
	if (runIndex < 0) return { paragraphId: found.id, runIndex: texts.length, offset: 0 };
	return { paragraphId: found.id, runIndex, offset: char - starts[runIndex]! };
}

/**
 * The body selection `from`..`to` of the editor document `doc` in automation positions, `model`
 * being the document the editor saves (its `documentModel`). Undefined when an end is not in a
 * body paragraph (a selection of table cells, or of a whole table).
 */
export function selectionRange(
	doc: ProseMirrorNode,
	from: number,
	to: number,
	model: DocumentModel,
): DocxSelectionRange | undefined {
	const paragraphs = bodyParagraphs(model.blocks);
	// A caret sits at the end of the run before it, where `insertDocxField` can still write.
	const start = position(doc, from, paragraphs, from === to);
	const end = from === to ? start : position(doc, to, paragraphs, true);
	if (!start || !end) return undefined;
	const text = doc.textBetween(from, to, '\n', (node) =>
		node.type.name === 'hardBreak' ? '\n' : '',
	);
	return { start, end, text };
}
