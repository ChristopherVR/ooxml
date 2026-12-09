import type { LayoutBlockBox, LayoutColumnBox, LayoutPageBox } from './result';
import type { LayoutBlock } from './input';
import { wrapsText } from './wrap';

export interface ColumnBalance {
	pageIndex: number;
	heightPx: number;
	paragraphSpacing?: true;
	/** The last column takes what the earlier ones leave, up to the page (two-column text bands). */
	lastColumnFull?: true;
}

/**
 * The height Word weighs a column of a balanced text band by: its lines, and each gap between two
 * lines (paragraph spacing) rounded up to whole heights of the line after it; the gap above the
 * column's first line does not count. R-equilibre-colonnes-b/-c (34 variants, Word 16): Word picks
 * the shortest first column that weighs at least as much as the second (V12 [3][6 lines, 6 pt
 * before]: 3 + 1 lines and a 6 pt gap against 5 lines; V2 [7][4, 18 pt before]: not 6 lines against
 * 1 + 4 lines and an 18 pt gap, but 7).
 */
/** Fraction of a line a gap must exceed to weigh as one more line (between 0.065 and 0.3, probes). */
const BALANCE_GAP_SLACK = 0.25;

export function balancedColumnWeight(column: LayoutColumnBox | undefined): number {
	let weight = 0;
	let previousBottom: number | undefined;
	for (const block of column?.blocks ?? []) {
		if (block.kind !== 'paragraph' || block.floating) continue;
		for (const line of block.lines) {
			const top = block.yPx + line.yPx;
			const height = Math.max(line.heightPx, 1e-6);
			if (previousBottom !== undefined) {
				const gap = top - previousBottom;
				// A gap of a few twips is not rounded up: 3054 (7 and 17 twips before) keeps two lines of
				// « Campos » in the first column, where a whole line per gap would leave one.
				if (gap > 0.01) weight += Math.ceil(gap / height - BALANCE_GAP_SLACK) * height;
			}
			weight += line.heightPx;
			previousBottom = top + line.heightPx;
		}
	}
	return weight;
}

/** Whether a two-column trial page satisfies Word's balance (`balancedColumnWeight`). */
export function balancedByWeight(page: LayoutPageBox | undefined): boolean {
	// The band's own columns are the last two of the page.
	const columns = page?.columns.slice(-2) ?? [];
	if (columns.length !== 2) return true;
	return balancedColumnWeight(columns[0]) >= balancedColumnWeight(columns[1]) - 1e-3;
}

export function endingParagraphSpacing(block: LayoutBlockBox | undefined): number {
	return block?.kind === 'paragraph' ? (block.lines.at(-1)?.spaceAfterPx ?? 0) : 0;
}

/** Word ends a balanced text band at its average filled height when every line fits above it. */
export function balancedParagraphBottom(columns: readonly LayoutColumnBox[]): number | undefined {
	const ends = columns.flatMap((column) => {
		const last = column.blocks.at(-1);
		if (!last) return [];
		const contentBottom = last.yPx + last.heightPx;
		return [{ contentBottom, fullBottom: contentBottom + endingParagraphSpacing(last) }];
	});
	if (ends.length < 2) return undefined;
	const average = ends.reduce((sum, end) => sum + end.fullBottom, 0) / ends.length;
	const contentBottom = Math.max(...ends.map((end) => end.contentBottom));
	return average > contentBottom + 1e-6 ? average : Math.max(...ends.map((end) => end.fullBottom));
}

/** Only layouts whose trial flow can preserve every indivisible unit are balanced. */
export function canBalanceBlock(block: LayoutBlock): boolean {
	if (block.kind === 'paragraph')
		// A column break can advance within the band. Trials that run out of columns fail the
		// page-count check, so the break never ends up on an extra page just to balance the band.
		return (
			!block.floats?.some(wrapsText) &&
			!block.textFrame &&
			!block.runs.some((run) => run.breakAfter === 'page')
		);
	return (
		block.rows.length > 0 &&
		block.rows.every((row) =>
			row.cells.every((cell) =>
				cell.paragraphs.every(
					(paragraph) => !paragraph.footnotes?.length && canBalanceBlock(paragraph),
				),
			),
		)
	);
}

/**
 * A copy of a page another section continues on, for one balancing trial: the trial appends
 * columns, blocks and notes to it but never changes the boxes already placed.
 */
function continuedPage(page: LayoutPageBox): LayoutPageBox {
	return {
		...page,
		columns: page.columns.map((column) => ({ ...column, blocks: column.blocks.slice() })),
		...(page.sectionIndices ? { sectionIndices: page.sectionIndices.slice() } : {}),
		...(page.floats ? { floats: page.floats.slice() } : {}),
		...(page.footnotes
			? {
					footnotes: page.footnotes.map((note) => ({
						...note,
						paragraphs: note.paragraphs.slice(),
					})),
				}
			: {}),
		...(page.footnoteColumnAreas
			? { footnoteColumnAreas: page.footnoteColumnAreas.map((area) => ({ ...area })) }
			: {}),
	};
}

/** One trial at a given column capacity, on copies of the pages a balancing trial may change. */
export function balanceTrial<T>(
	basePages: LayoutPageBox[],
	heightPx: number,
	run: (pages: LayoutPageBox[], heightPx: number) => T,
	baseTail?: LayoutPageBox,
): { pages: LayoutPageBox[]; flow: T } {
	const pages = baseTail ? [...basePages.slice(0, -1), continuedPage(baseTail)] : basePages.slice();
	return { pages, flow: run(pages, heightPx) };
}

/** Reflow only the final page at a lower column capacity, retaining earlier pages' capacity. */
export function balanceColumns<T extends { balanceValid: boolean }>(
	basePages: LayoutPageBox[],
	pageIndex: number,
	fullHeightPx: number,
	run: (pages: LayoutPageBox[], heightPx: number) => T,
	baseTail?: LayoutPageBox,
	accept: (pages: LayoutPageBox[]) => boolean = () => true,
): { pages: LayoutPageBox[]; flow: T; heightPx: number } {
	// Earlier pages in basePages are read-only during a trial; only the continued tail page
	// (if any) can be appended to, so cloning only that single tail page avoids up to 18
	// full-document deep clones per balanced multi-column section.
	const prefix = baseTail ? basePages.slice(0, -1) : basePages;
	const attempt = (heightPx: number) => {
		const pages = baseTail ? [...prefix, continuedPage(baseTail)] : prefix.slice();
		const flow = run(pages, heightPx);
		return { pages, flow };
	};
	let low = 0;
	let high = fullHeightPx;
	let best = { ...attempt(high), heightPx: high };
	// Word capacities are in twips. Resolve below one twip without requiring a font-specific
	// line height or splitting a keep-together group at the trial page height.
	for (let step = 0; step < 16 && high - low > 1 / 15; step++) {
		const middle = (low + high) / 2;
		const candidate = attempt(middle);
		if (
			candidate.pages.length <= pageIndex + 1 &&
			candidate.flow.balanceValid &&
			accept(candidate.pages)
		) {
			high = middle;
			best = { ...candidate, heightPx: middle };
		} else low = middle;
	}
	return best;
}
