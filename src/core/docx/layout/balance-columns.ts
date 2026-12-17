import type { LayoutBlockBox, LayoutColumnBox, LayoutPageBox, LayoutTableBox } from './result';
import type { LayoutBlock, LayoutFloat, LayoutTable } from './input';
import { wrapsText } from './wrap';
import { laidOutInCell } from './cell-floats';

export interface ColumnBalance {
	pageIndex: number;
	heightPx: number;
	paragraphSpacing?: true;
}

/**
 * The step Word grows a balanced text band by: the height of its shortest line. Word takes the
 * smallest whole number of these steps at which the first column, filled line by line, leaves
 * the rest room in the second, the gap above the second column's first line included (it is
 * drawn there). 72 probes (R-equilibre-colonnes-b..-f, Word 16): [7][18 pt before, 4] of 13.8 pt
 * lines does not split 6 / 5 at 83 pt, between 6 and 7 steps, but 7 / 4; [3][10 twips before,
 * 6] splits 3 + 1 / 5 at 5 steps; 3054's band (lines of 15.9, 13.2 and 12 pt) splits 8 / 9 at
 * 11 steps of 12 pt, and 7 / 10 at 10 steps without its 17 and 7 twip gaps.
 */
export function balanceStepPx(
	page: LayoutPageBox | undefined,
	sectionIndex: number,
): number | undefined {
	let step: number | undefined;
	for (const column of page?.columns ?? []) {
		if (column.sectionIndex !== undefined && column.sectionIndex !== sectionIndex) continue;
		for (const block of column.blocks) {
			if (block.kind !== 'paragraph' || block.floating) continue;
			for (const line of block.lines)
				if (line.heightPx > 0) step = Math.min(step ?? line.heightPx, line.heightPx);
		}
	}
	return step;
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
export function canBalanceBlock(block: LayoutBlock, inCell = false): boolean {
	if (block.kind === 'paragraph')
		// A column break can advance within the band. Trials that run out of columns fail the
		// page-count check, so the break never ends up on an extra page just to balance the band.
		return (
			// An object laid out in its table cell only makes its row taller (M-112: a figure
			// table in a balanced two-column section; Word balances the band around it).
			!block.floats?.some((float) => wrapsText(float) && !(inCell && laidOutInCell(float))) &&
			!block.textFrame &&
			!block.runs.some((run) => run.breakAfter === 'page')
		);
	return (
		block.rows.length > 0 &&
		block.rows.every((row) =>
			row.cells.every((cell) =>
				cell.paragraphs.every(
					(paragraph) => !paragraph.footnotes?.length && canBalanceBlock(paragraph, true),
				),
			),
		)
	);
}

const wrapsInCell = (float: LayoutFloat) => wrapsText(float) && laidOutInCell(float);

/**
 * Whether a balancing trial cut, between the columns of the balanced page, a table row whose cell
 * holds a wrapping picture laid out in the cell. A row split copies its paragraphs' pictures into
 * both fragments and measures only their lines, so the picture would be drawn twice or hang below
 * the cut: such rows stay whole while the band is balanced.
 */
export function splitsCellFloatRow(table: LayoutTable, page: LayoutPageBox): boolean {
	const fragments = page.columns.flatMap((column) =>
		column.blocks.filter(
			(box): box is LayoutTableBox => box.kind === 'table' && box.blockId === table.id,
		),
	);
	if (fragments.length < 2) return false;
	return table.rows.some((row) => {
		const paragraphs = row.cells.flatMap((cell) => cell.paragraphs);
		if (!paragraphs.some((paragraph) => paragraph.floats?.some(wrapsInCell))) return false;
		const ids = new Set(paragraphs.map((paragraph) => paragraph.id));
		const holding = fragments.filter((fragment) =>
			fragment.rows.some(
				(placed) =>
					!placed.repeated && placed.cells.some((cell) => cell.some((box) => ids.has(box.blockId))),
			),
		);
		return holding.length > 1;
	});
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
	stepPx?: number,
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
	const fits = (candidate: { pages: LayoutPageBox[]; flow: T }) =>
		candidate.pages.length <= pageIndex + 1 && candidate.flow.balanceValid;
	if (stepPx) {
		// Whole steps; a hair above each so that lines exactly filling it fit, never past the page.
		const stepHeight = (steps: number) => Math.min(steps * stepPx + 1e-3, fullHeightPx);
		let low = 0;
		let high = Math.floor(fullHeightPx / stepPx);
		// The search narrows down from `high` steps, so they must fit. When they do not, the band needs
		// the part of the column below its last whole step and takes the full height (H0, Word 16:
		// 48 lines and a 10 pt gap fill a column of 48.9 steps).
		const top = attempt(stepHeight(high));
		if (!fits(top)) return { ...attempt(fullHeightPx), heightPx: fullHeightPx };
		let best = { ...top, heightPx: stepHeight(high) };
		while (high - low > 1) {
			const steps = Math.floor((low + high) / 2);
			const heightPx = stepHeight(steps);
			const candidate = attempt(heightPx);
			if (fits(candidate)) {
				high = steps;
				best = { ...candidate, heightPx };
			} else low = steps;
		}
		return best;
	}
	let best = { ...attempt(fullHeightPx), heightPx: fullHeightPx };
	let low = 0;
	let high = fullHeightPx;
	// Word capacities are in twips. Resolve below one twip without requiring a font-specific
	// line height or splitting a keep-together group at the trial page height.
	for (let step = 0; step < 16 && high - low > 1 / 15; step++) {
		const middle = (low + high) / 2;
		const candidate = attempt(middle);
		if (fits(candidate)) {
			high = middle;
			best = { ...candidate, heightPx: middle };
		} else low = middle;
	}
	return best;
}
