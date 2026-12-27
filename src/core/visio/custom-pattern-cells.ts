import type { Cell, Cells } from './sheet';

/** The cells that can name a pattern master with `USE("name")`. */
export const CUSTOM_PATTERN_CELLS = [
	'LinePattern',
	'FillPattern',
	'BeginArrow',
	'EndArrow',
] as const;
export type CustomPatternCell = (typeof CUSTOM_PATTERN_CELLS)[number];

/** Whether the cell holds 254, the value Visio saves for a pattern from a master. */
export const isCustomPattern = (cells: Cells, cell: CustomPatternCell): boolean =>
	Number(cells.get(cell)?.value) === 254;
export const hasCustomPattern = (cells: Cells): boolean =>
	CUSTOM_PATTERN_CELLS.some((cell) => isCustomPattern(cells, cell));
/** Only these cells: they are kept until all pages are read. */
export const customPatternCells = (cells: Cells): Cells =>
	new Map(
		CUSTOM_PATTERN_CELLS.flatMap((name): [string, Cell][] => {
			const cell = cells.get(name);
			return cell ? [[name, cell]] : [];
		}),
	);
