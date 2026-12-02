import type { LayoutPageBox } from './result';
import type { LayoutBlock } from './input';

/** Only layouts whose trial flow can preserve every indivisible unit are balanced. */
export function canBalanceBlock(block: LayoutBlock): boolean {
	if (block.kind === 'paragraph')
		// A column break can advance within the band. Trials that run out of columns fail the
		// page-count check, so the break never ends up on an extra page just to balance the band.
		return (
			!block.floats?.length &&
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
		const pages = baseTail ? [...prefix, structuredClone(baseTail)] : prefix.slice();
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
