import type { LayoutBlockBox, LayoutColumnBox, LayoutPageBox } from './result';
import type { LayoutBlock } from './input';
import { wrapsText } from './wrap';
import { laidOutInCell } from './cell-floats';

export interface ColumnBalance {
	pageIndex: number;
	heightPx: number;
	paragraphSpacing?: true;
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

/** Reflow only the final page at a lower column capacity, retaining earlier pages' capacity. */
export function balanceColumns<T extends { balanceValid: boolean }>(
	basePages: LayoutPageBox[],
	pageIndex: number,
	fullHeightPx: number,
	run: (pages: LayoutPageBox[], heightPx: number) => T,
	baseTail?: LayoutPageBox,
): { pages: LayoutPageBox[]; flow: T } {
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
	let best = attempt(high);
	// Word capacities are in twips. Resolve below one twip without requiring a font-specific
	// line height or splitting a keep-together group at the trial page height.
	for (let step = 0; step < 16 && high - low > 1 / 15; step++) {
		const middle = (low + high) / 2;
		const candidate = attempt(middle);
		if (candidate.pages.length <= pageIndex + 1 && candidate.flow.balanceValid) {
			high = middle;
			best = candidate;
		} else low = middle;
	}
	return best;
}
