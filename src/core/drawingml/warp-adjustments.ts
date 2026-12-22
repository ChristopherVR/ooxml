import type { DrawingTextWarp } from './text-model';

/** The adjustments of a warp's `a:avLst` (`adj` or `adj1`, and `adj2`), as `val` numbers. */
export function readWarpAdjustments(
	warp: DrawingTextWarp | undefined,
): [number | undefined, number | undefined] {
	const value = (...names: string[]) => {
		const formula = warp?.guides?.find((guide) => names.includes(guide.name))?.formula;
		const match = /^val\s+(-?\d+(?:\.\d+)?)$/u.exec(formula?.trim() ?? '');
		return match ? Number(match[1]) : undefined;
	};
	return [value('adj', 'adj1'), value('adj2')];
}
