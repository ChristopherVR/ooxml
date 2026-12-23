// Cell margins of RTF tables: `\trgaph`, the row defaults `\trpaddl` and the like, and a cell's own
// `\clpadl` and the like, each side with its unit (`\trpaddfl3`: twips; 0 leaves it to `\trgaph`).
import type { TableCellMargins } from '../table-model';
import { signedTwips } from '../units';
import type { RtfControl } from './rtf-syntax';

type Side = 'top' | 'right' | 'bottom' | 'left';
const TWIPS = 3;
const ROW: Readonly<Record<string, Side>> = { t: 'top', r: 'right', b: 'bottom', l: 'left' };
// The specification names `\clpadl` the left margin and `\clpadt` the top one, but the files Word
// writes, and how it reads them, have the two the other way round (long reported in public, and
// followed by other readers and writers). Rows are as specified.
const CELL: Readonly<Record<string, Side>> = { t: 'left', r: 'right', b: 'bottom', l: 'top' };

export interface RtfPadding {
	sizes: Partial<Record<Side, number>>;
	units: Partial<Record<Side, number>>;
}

/** Reads a margin control into the row's or the cell's margins; false for any other control. */
export function readPadding(
	{ word, value }: RtfControl,
	padding: (part: 'cell' | 'row') => RtfPadding,
): boolean {
	const match = /^(trpadd|clpad)(f?)([trbl])$/.exec(word);
	if (!match) return false;
	const cell = match[1] === 'clpad';
	const side = (cell ? CELL : ROW)[match[3]!]!;
	const part = padding(cell ? 'cell' : 'row');
	const target = match[2] ? part.units : part.sizes;
	if (value !== undefined) target[side] = value;
	return true;
}

/** The margins that are stated, `gap` (`\trgaph`) standing in for a side of the row without one. */
export function statedMargins(padding: RtfPadding | undefined, gap?: number): TableCellMargins {
	const margins: TableCellMargins = {};
	const set = (side: Side, value: number | undefined) => {
		if (value !== undefined && value >= 0 && value <= 31680) margins[side] = signedTwips(value);
	};
	for (const side of ['top', 'right', 'bottom', 'left'] as const) {
		if (padding?.units[side] === TWIPS) set(side, padding.sizes[side] ?? 0);
		else if (side === 'left' || side === 'right') set(side, gap);
	}
	return margins;
}
