import { documentParagraphs } from '../docx/cell-blocks';
import { holdsCommentReference } from '../docx/comment-points';
import { paragraphStyleId, styleCatalogsOf } from '../docx/edit-styles';
import type { Block, DocumentModel, Paragraph, TextRun } from '../docx/model';
import { withFieldCodeFormatting } from '../docx/field-result-spans';
import { paragraphMarkRun } from '../docx/paragraph-mark';
import { loadDocx } from '../docx/parse';
import {
	paragraphAnchors,
	paragraphTextLength,
	withWholeParagraphRanges,
	type TextAnchor,
} from '../docx/text-anchors';
import { docxBodyParagraphs } from './docx';

/** Headless Word paragraph and run structure edits, shared by MCP and other adapters. */

/** The list a paragraph sits in (the body, or a cell of a body table) and its index there. */
export function placeOf(
	model: DocumentModel,
	paragraphId: string,
): { list: Block[]; index: number } {
	const lists: Block[][] = [model.blocks];
	for (const block of model.blocks)
		if (block.type === 'table')
			for (const row of block.rows)
				for (const cell of row) {
					if (!cell.paragraphs.some((paragraph) => paragraph.id === paragraphId)) continue;
					// Such a cell is written in its source order, which these edits do not update.
					if (cell.sourceBlocks)
						throw new Error(
							'Paragraphs of a cell holding a nested table cannot be added or removed',
						);
					lists.push(cell.paragraphs);
				}
	for (const list of lists) {
		const index = list.findIndex((block) => block.type === 'paragraph' && block.id === paragraphId);
		if (index >= 0) return { list, index };
	}
	throw new Error('Paragraph does not exist');
}

/** An edit there would not be tracked, so these tools leave tracked documents alone. */
export function refuseTracked(model: DocumentModel): void {
	if (model.trackChanges)
		throw new Error('Track Changes is on in this document: this edit would not be tracked');
}

/** The paragraph's own formatting a new neighbour takes, as Word's Enter copies it. */
export function formattingOf(paragraph: Paragraph): Partial<Paragraph> {
	const {
		type: _type,
		id: _id,
		runs: _runs,
		markRevision: _mark,
		markInsertion: _insertion,
		formatRevision: _format,
		numberingRevision: _numbering,
		bookmarks: _bookmarks,
		bookmarkAnchors: _anchors,
		permissions: _permissions,
		restoredParagraphPropertiesXml: _restored,
		sourceParagraphPropertiesXml: _source,
		dropCap: _dropCap,
		...formatting
	} = paragraph;
	return structuredClone(formatting);
}

/** A paragraph style named by its id or its name. */
function styleIdOf(model: DocumentModel, style: string): string {
	const styles = model.paragraphStyles?.styles ?? {};
	if (Object.hasOwn(styles, style)) return style;
	const named = Object.entries(styles).find(
		([, definition]) => definition.name?.toLowerCase() === style.toLowerCase(),
	);
	if (!named) throw new Error(`No paragraph style has the id or name ${JSON.stringify(style)}`);
	return named[0];
}

/**
 * Text typed after Enter continues the character formatting at the caret: the neighbour's last
 * text run after it, its first before it, else its paragraph mark's.
 */
function typedLike(neighbour: Paragraph, position: 'before' | 'after', text: string): TextRun {
	const texts = neighbour.runs.filter(
		(run) => run.text && !run.symbol && !run.symbols && !run.positionalTab,
	);
	const run = position === 'after' ? texts.at(-1) : texts[0];
	return withFieldCodeFormatting({ text: '' }, run ?? paragraphMarkRun(neighbour), text);
}

export interface DocxParagraphInsertion {
	paragraphId: string;
	position: 'before' | 'after';
	text?: string | undefined;
	/** An existing paragraph style, by id or name. */
	style?: string | undefined;
}

/**
 * Inserts a paragraph before or after another, in the body or in a table cell, and returns the id
 * the new paragraph has when the document is read again (paragraph ids are positions, so those
 * after it change). Like Enter in Word it takes the neighbour's paragraph formatting, its block
 * content controls and the character formatting at its edge (`typedLike`), or, after a
 * paragraph whose style names a following style (and that is not in a list), that style alone.
 * An explicit `style` gives the new paragraph that style and no direct formatting.
 */
export async function insertDocxParagraph(bytes: Uint8Array, insertion: DocxParagraphInsertion) {
	const { paragraphId, position, text = '' } = insertion;
	const loaded = await loadDocx(bytes);
	const { model } = loaded;
	refuseTracked(model);
	const { list, index } = placeOf(model, paragraphId);
	const neighbour = list[index] as Paragraph;
	const own = paragraphStyleId(styleCatalogsOf(model), neighbour.style);
	const following = own && model.paragraphStyles?.styles[own]?.next;
	const next =
		position === 'after' &&
		following &&
		following !== own &&
		!neighbour.numbering &&
		Object.hasOwn(model.paragraphStyles?.styles ?? {}, following)
			? following
			: undefined;
	const style = insertion.style === undefined ? next : styleIdOf(model, insertion.style);
	const controls = {
		...(neighbour.contentControl && { contentControl: neighbour.contentControl }),
		...(neighbour.outerContentControls && {
			outerContentControls: neighbour.outerContentControls,
		}),
	};
	const format: TextRun = style ? { text } : typedLike(neighbour, position, text);
	const paragraph: Paragraph = {
		...(style ? { ...controls, style } : formattingOf(neighbour)),
		type: 'paragraph',
		id: `${neighbour.id}-inserted`,
		runs: text ? [format] : [],
	};
	list.splice(position === 'after' ? index + 1 : index, 0, paragraph);
	const at = docxBodyParagraphs(model).indexOf(paragraph);
	const saved = await loaded.save();
	const id = docxBodyParagraphs((await loadDocx(saved)).model)[at]?.id;
	return { bytes: saved, id, warnings: model.warnings };
}

/** Whether a field opens in the runs and closes in another paragraph, or the reverse. */
function crossesField(runs: readonly TextRun[]): boolean {
	let depth = 0;
	for (const run of runs) {
		if (run.fieldChar === 'begin') depth++;
		else if (run.fieldChar === 'end' && --depth < 0) return true;
	}
	return depth !== 0;
}

/**
 * Deletes a paragraph of the body or of a table cell. The last paragraph of its story or cell, a
 * paragraph ending a section, and one holding what reaches past it (a field, a bookmark, a
 * comment) or a note reference stay, with an error saying why.
 */
export async function deleteDocxParagraph(bytes: Uint8Array, paragraphId: string) {
	const { bytes: saved, warnings } = await deleteDocxParagraphs(bytes, {
		paragraphId,
		keepBookmarks: false,
	});
	return { bytes: saved, warnings };
}

export interface DocxParagraphsDeletion {
	paragraphId: string;
	/** The last paragraph deleted (inclusive), in the same story or cell; by default the first. */
	lastParagraphId?: string | undefined;
	/**
	 * Move the bookmarks of what is deleted to the paragraph after it (the default), at its start,
	 * instead of deleting them: a bookmark the deletion cuts then keeps its other edge.
	 */
	keepBookmarks?: boolean | undefined;
}

/** A paragraph's bookmark edges, a bookmark it names without placing it covering it whole. */
const bookmarkEdges = (paragraph: Paragraph): TextAnchor[] =>
	withWholeParagraphRanges(
		paragraph.bookmarkAnchors?.anchors ?? [],
		paragraph.bookmarks ?? [],
		paragraphTextLength(paragraph.runs),
	);

/** Consecutive blocks of one story or cell: the list they sit in, the first and the last. */
export interface BlockSpan {
	list: Block[];
	from: number;
	to: number;
}

/**
 * Throws, saying why, when deleting `span` would break the document or lose something silently:
 * the end of the story or cell (whose blocks would be `rest`), a section end, a field or comment
 * crossing the edge, a note reference or, unless bookmarks are kept, one the deletion would cut.
 */
export function assertDeletable(
	model: DocumentModel,
	{ list, from, to }: BlockSpan,
	rest: readonly Block[],
	keepBookmarks: boolean,
): void {
	const removed = list.slice(from, to + 1);
	const paragraphs = documentParagraphs(removed);
	const runs = paragraphs.flatMap((paragraph) => paragraph.runs);
	const ids = new Set(paragraphs.map((paragraph) => paragraph.id));
	// The last section is the body's own, which no paragraph ends.
	const endsSection = model.sections
		?.slice(0, -1)
		.some((section) => section.endsAtBlockId !== undefined && ids.has(section.endsAtBlockId));
	const count = new Map<string, number>();
	for (const edge of paragraphs.flatMap(bookmarkEdges))
		count.set(edge.name, (count.get(edge.name) ?? 0) + 1);
	const cut = [...count.values()].some((edgesIn) => edgesIn === 1);
	const one = removed.length === 1;
	const why = (
		[
			[rest.at(-1)?.type !== 'paragraph', 'a story or cell must still end with a paragraph'],
			[endsSection, one ? 'it ends a section' : 'one of them ends a section'],
			[crossesField(runs), `a field crosses ${one ? 'its' : 'their'} edge`],
			[
				runs.some((run) => run.commentIds?.length),
				`${one ? 'it holds' : 'they hold'} a comment range`,
			],
			[
				paragraphs.some(holdsCommentReference),
				`${one ? 'it holds' : 'they hold'} the mark of a comment`,
			],
			[
				runs.some((run) => run.noteReference),
				`${one ? 'it holds' : 'they hold'} a footnote or endnote reference`,
			],
			[!keepBookmarks && cut, `a bookmark crosses ${one ? 'its' : 'their'} edge`],
		] as const
	).find(([hit]) => hit)?.[1];
	if (why)
		throw new Error(`${one ? 'This paragraph' : 'These paragraphs'} cannot be deleted: ${why}`);
}

/** Takes `span` out of its list and returns the names of the bookmarks it moved, if kept. */
export function removeBlocks({ list, from, to }: BlockSpan, keepBookmarks: boolean): string[] {
	const edges = documentParagraphs(list.slice(from, to + 1)).flatMap(bookmarkEdges);
	const moved = keepBookmarks ? [...new Set(edges.map((edge) => edge.name))] : [];
	if (moved.length) {
		const after = list[to + 1];
		const before = list[from - 1];
		const [target, offset] =
			after?.type === 'paragraph'
				? [after, 0]
				: before?.type === 'paragraph'
					? [before, paragraphTextLength(before.runs)]
					: [documentParagraphs(after ? [after] : [])[0]!, 0];
		const placed = edges.map(({ name, edge }): TextAnchor => ({ name, edge, offset }));
		target.bookmarkAnchors = paragraphAnchors(target.runs, [
			...(target.bookmarkAnchors?.anchors ?? []),
			...placed,
		]);
		const starts = placed.filter((edge) => edge.edge === 'start').map((edge) => edge.name);
		if (starts.length) target.bookmarks = [...(target.bookmarks ?? []), ...starts];
	}
	list.splice(from, to - from + 1);
	return moved;
}

/**
 * Deletes consecutive blocks of the body, tables included, or consecutive paragraphs of a table
 * cell: from the paragraph `paragraphId` to `lastParagraphId`. What would leave the document
 * broken or lose something silently is refused with the reason: the end of the story or cell, a
 * section end, a field or comment crossing the edge, a note reference. Bookmarks move to the
 * paragraph after the deletion (to the end of the one before it at the end of a story), unless
 * `keepBookmarks` is false: they then go, and a bookmark the deletion would cut is refused.
 */
export async function deleteDocxParagraphs(bytes: Uint8Array, deletion: DocxParagraphsDeletion) {
	const { paragraphId, lastParagraphId = paragraphId, keepBookmarks = true } = deletion;
	const loaded = await loadDocx(bytes);
	const { model } = loaded;
	refuseTracked(model);
	const start = placeOf(model, paragraphId);
	const end = placeOf(model, lastParagraphId);
	if (start.list !== end.list || end.index < start.index)
		throw new Error(
			'The last paragraph must be in the same story or cell as the first, at or after it',
		);
	const { list } = start;
	const span = { list, from: start.index, to: end.index };
	const rest = [...list.slice(0, start.index), ...list.slice(end.index + 1)];
	assertDeletable(model, span, rest, keepBookmarks);
	const movedBookmarks = removeBlocks(span, keepBookmarks);
	return {
		bytes: await loaded.save(),
		deleted: end.index - start.index + 1,
		movedBookmarks,
		warnings: model.warnings,
	};
}

export interface DocxRunSplit {
	paragraphId: string;
	runIndex: number;
	/** Where in the run's text, in UTF-16 code units, strictly inside it. */
	offset: number;
}

/**
 * Splits an ordinary text run in two at `offset`, both halves keeping its formatting, hyperlink
 * and content control, so another tool can reach a passage that starts or ends inside a run.
 */
export async function splitDocxRun(bytes: Uint8Array, split: DocxRunSplit) {
	const { paragraphId, runIndex, offset } = split;
	const loaded = await loadDocx(bytes);
	const paragraph = docxBodyParagraphs(loaded.model).find((item) => item.id === paragraphId);
	const run = paragraph?.runs[runIndex];
	if (!paragraph || !run) throw new Error('Paragraph or run does not exist');
	if (
		run.field ||
		run.fieldChar ||
		run.fieldCode !== undefined ||
		run.formField ||
		run.revision ||
		run.equation ||
		run.image ||
		run.break ||
		run.noteReference ||
		run.noteMark
	)
		throw new Error('Only ordinary text runs can be split');
	const low = run.text.charCodeAt(offset);
	if (offset <= 0 || offset >= run.text.length || (low >= 0xdc00 && low <= 0xdfff))
		throw new Error(`The offset must be a character position from 1 to ${run.text.length - 1}`);
	paragraph.runs.splice(
		runIndex,
		1,
		{ ...run, text: run.text.slice(0, offset) },
		{ ...structuredClone(run), text: run.text.slice(offset) },
	);
	return { bytes: await loaded.save(), warnings: loaded.model.warnings };
}
