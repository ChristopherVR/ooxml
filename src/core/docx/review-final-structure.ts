import type { Block, DocumentModel, Paragraph, Table, TableCell } from './model';
import { documentBlockLists } from './document-paragraphs';
import { isEmptyParagraph } from './paragraph-content';
import { isRunHiddenForReview } from './review-formatting-display';

/** Final (No Markup) drops what was deleted; Original drops what was inserted. */
type StructureMode = 'final' | 'original';
const GONE: Record<StructureMode, readonly string[]> = {
	final: ['delete', 'moveFrom'],
	original: ['insert', 'moveTo'],
};
const markGone = (paragraph: Paragraph, mode: StructureMode): boolean =>
	GONE[mode].includes(paragraph.markRevision?.kind ?? '');
const rowGone = (table: Table, index: number, mode: StructureMode): boolean => {
	const row = table.rowProperties?.[index];
	return (
		GONE[mode].includes(row?.revision?.kind ?? '') ||
		(mode === 'original' && Boolean(row?.insertion))
	);
};

function hasReviewStructure(model: DocumentModel, mode: StructureMode): boolean {
	const found = (blocks: Block[]): boolean =>
		blocks.some((block) =>
			block.type === 'paragraph'
				? markGone(block, mode)
				: block.rows.some(
						(row, index) =>
							rowGone(block, index, mode) ||
							row.some((cell) => found(cell.paragraphs) || found(cell.sourceBlocks ?? [])),
					),
		);
	return documentBlockLists(model).some(found);
}

/** Grid column where each cell of a row starts. */
function columns(row: TableCell[]): number[] {
	let column = 0;
	return row.map((cell) => {
		const start = column;
		column += cell.gridSpan ?? 1;
		return start;
	});
}

/**
 * The rows that survive, with a vertical merge whose first row was deleted handed on: the first
 * surviving continuation becomes the merge's start and takes the deleted start cell (its content
 * included), so the merged text is not lost.
 */
function survivingRows(table: Table, mode: StructureMode): { row: TableCell[]; index: number }[] {
	const kept: { row: TableCell[]; index: number }[] = [];
	const pending = new Map<number, TableCell>();
	for (const [index, row] of table.rows.entries()) {
		const starts = columns(row);
		if (rowGone(table, index, mode)) {
			for (const [i, cell] of row.entries()) {
				if (cell.verticalMerge === 'restart') pending.set(starts[i]!, cell);
				else if (cell.verticalMerge !== 'continue') pending.delete(starts[i]!);
			}
			continue;
		}
		const next = row.map((cell, i) => {
			const column = starts[i]!;
			const start = pending.get(column);
			pending.delete(column);
			return start && cell.verticalMerge === 'continue'
				? { ...start, verticalMerge: 'restart' as const }
				: cell;
		});
		kept.push({ row: next, index });
	}
	return kept;
}

/** The final view of a table, or nothing when every row was deleted. */
function reviewTable(
	table: Table,
	mode: StructureMode,
	joined?: (id: string) => void,
): Table | undefined {
	const kept = survivingRows(table, mode);
	if (!kept.length) return undefined;
	return {
		...table,
		rows: kept.map(({ row }) =>
			row.map((cell) => ({
				...cell,
				paragraphs: joinMarks(cell.paragraphs, mode, joined) as Paragraph[],
				...(cell.sourceBlocks ? { sourceBlocks: joinMarks(cell.sourceBlocks, mode, joined) } : {}),
			})),
		),
		...(table.rowProperties
			? { rowProperties: kept.flatMap(({ index }) => table.rowProperties![index] ?? []) }
			: {}),
	};
}

/**
 * A list with its deleted paragraph marks joined to the next paragraph, as Word's final view
 * shows. The last paragraph of a list keeps its mark: a cell's last mark ends the cell.
 */
function joinMarks(blocks: Block[], mode: StructureMode, joined?: (id: string) => void): Block[] {
	const result: Block[] = [];
	let carried: Paragraph | undefined;
	for (const [index, block] of blocks.entries()) {
		if (block.type === 'table') {
			const table = reviewTable(block, mode, joined);
			if (!table) continue;
			if (carried && !isEmptyParagraph(carried)) result.push(carried);
			carried = undefined;
			result.push(table);
			continue;
		}
		const merged = carried?.runs.length
			? { ...block, runs: [...carried.runs, ...block.runs] }
			: undefined;
		const paragraph = merged ?? block;
		carried = undefined;
		if (markGone(paragraph, mode) && index < blocks.length - 1) {
			carried = {
				...paragraph,
				runs: paragraph.runs.filter((run) => !isRunHiddenForReview(run, mode)),
			};
			continue;
		}
		if (merged) joined?.(merged.id);
		result.push(paragraph);
	}
	if (carried && !isEmptyParagraph(carried)) result.push(carried);
	return result;
}

/**
 * The structure of Word's final view (No Markup): rows deleted with tracking are gone, a
 * paragraph whose mark was deleted joins the next paragraph, and a section whose last block went
 * is merged into the next one (Word removes the break). Returns a copy; `model` is untouched.
 * Joined paragraphs have projected source offsets. The callback identifies those blocks.
 */
export function finalReviewStructure(
	model: DocumentModel,
	joined?: (id: string) => void,
): DocumentModel {
	return reviewStructure(model, 'final', joined);
}

/**
 * The structure of Word's Original view, as {@link finalReviewStructure} for the other side: rows
 * inserted with tracking are gone, and a paragraph whose mark was inserted joins the next one.
 */
export function originalReviewStructure(
	model: DocumentModel,
	joined?: (id: string) => void,
): DocumentModel {
	return reviewStructure(model, 'original', joined);
}

function reviewStructure(
	model: DocumentModel,
	mode: StructureMode,
	joined?: (id: string) => void,
): DocumentModel {
	if (!hasReviewStructure(model, mode)) return model;
	const swap = <T extends { blocks: Block[] }>(story: T): T => ({
		...story,
		blocks: joinMarks(story.blocks, mode, joined),
	});
	const slots = <T extends object>(value: T): T =>
		Object.fromEntries(
			Object.entries(value as Record<string, { blocks: Block[] } | undefined>).map(
				([key, content]) => [key, content ? swap(content) : content],
			),
		) as T;
	const blocks = joinMarks(model.blocks, mode, joined);
	const alive = new Set(blocks.map((block) => block.id));
	const last = blocks.at(-1)?.id;
	const sections = model.sections
		?.flatMap((section, index, all) => {
			if (alive.has(section.endsAtBlockId)) return [section];
			// A section's break went with its last block: the text joins the following section.
			if (index < all.length - 1) return [];
			return [last === undefined ? section : { ...section, endsAtBlockId: last }];
		})
		.map((section) => ({
			...section,
			...(section.headers ? { headers: slots(section.headers) } : {}),
			...(section.footers ? { footers: slots(section.footers) } : {}),
		}));
	return {
		...model,
		blocks,
		...(sections ? { sections } : {}),
		...(model.footnotes ? { footnotes: model.footnotes.map(swap) } : {}),
		...(model.endnotes ? { endnotes: model.endnotes.map(swap) } : {}),
		...(model.footnoteSeparators ? { footnoteSeparators: slots(model.footnoteSeparators) } : {}),
	};
}
