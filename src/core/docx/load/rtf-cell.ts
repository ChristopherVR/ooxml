// Borders, shading and row properties of RTF tables, as the RTF 1.9.1 specification lists them.
import { isPercentageShading, type PercentageShading } from '../percentage-shading';
import type { TableBorderSide, TableBorders, TableRowProperties } from '../table-model';
import type { StBorder } from '../generated/wml-simple-types';
import type { TableCell } from '../model';
import { eighthPoints, twips } from '../units';
import type { RtfControl } from './rtf-syntax';

/** Whether a control describes a table row, one of its cells, or a border. */
export const isRowWord = (word: string): boolean =>
	/^(?:tr[a-z]|cl[a-z]|brdr|brsp$|cellx$|chbrdr$|box$)/.test(word);

const STYLES = new Map<string, StBorder>([
	['brdrs', 'single'],
	['brdrth', 'thick'],
	['brdrdb', 'double'],
	['brdrdot', 'dotted'],
	['brdrdash', 'dashed'],
	['brdrhair', 'single'],
	['brdrdashsm', 'dashSmallGap'],
	['brdrdashd', 'dotDash'],
	['brdrdashdd', 'dotDotDash'],
	['brdrtriple', 'triple'],
	['brdrtnthsg', 'thinThickSmallGap'],
	['brdrthtnsg', 'thickThinSmallGap'],
	['brdrtnthtnsg', 'thinThickThinSmallGap'],
	['brdrtnthmg', 'thinThickMediumGap'],
	['brdrthtnmg', 'thickThinMediumGap'],
	['brdrtnthtnmg', 'thinThickThinMediumGap'],
	['brdrtnthlg', 'thinThickLargeGap'],
	['brdrthtnlg', 'thickThinLargeGap'],
	['brdrtnthtnlg', 'thinThickThinLargeGap'],
	['brdrwavy', 'wave'],
	['brdrwavydb', 'doubleWave'],
	['brdrdashdotstr', 'dashDotStroked'],
	['brdremboss', 'threeDEmboss'],
	['brdrengrave', 'threeDEngrave'],
	['brdroutset', 'outset'],
	['brdrinset', 'inset'],
	['brdrnone', 'none'],
	['brdrtbl', 'none'],
	['brdrnil', 'nil'],
]);
type Side = keyof TableBorders;
const CELL_SIDES = new Map<string, Side>([
	['clbrdrt', 'top'],
	['clbrdrb', 'bottom'],
	['clbrdrl', 'left'],
	['clbrdrr', 'right'],
]);
const ROW_SIDES = new Map<string, Side>([
	['trbrdrt', 'top'],
	['trbrdrb', 'bottom'],
	['trbrdrl', 'left'],
	['trbrdrr', 'right'],
	['trbrdrh', 'insideH'],
	['trbrdrv', 'insideV'],
]);
const PATTERNS = [5, 10, 12, 15, 20, 25, 30, 35, 37, 40, 45, 50, 55, 60, 62, 65, 70, 75, 80, 85]
	.concat(87, 90, 95)
	.map((amount) => ({ amount, pattern: `pct${amount}` }));

type Palette = readonly (string | undefined)[];

/** Border controls in the order they come: a side, then its style, width and colour. */
export class RtfBorders {
	private side: TableBorderSide | undefined;

	constructor(private readonly palette: Palette) {}

	/** Reads one control into `borders`; false when it is not about a border. */
	read({ word, value }: RtfControl, borders: (part: 'cell' | 'row') => TableBorders): boolean {
		const cell = CELL_SIDES.get(word);
		const name = cell ?? ROW_SIDES.get(word);
		if (name) {
			this.side = borders(cell ? 'cell' : 'row')[name] = {};
			return true;
		}
		// `\brdrt` and the like name a side of a paragraph: what follows is not this table's.
		if (!this.side || !/^br(?:dr|sp)/.test(word) || /^brdr(?:[tblr]|btw|bar)$/.test(word)) {
			this.side = undefined;
			return false;
		}
		const style = STYLES.get(word);
		if (style) {
			this.side.style = style;
			if (word === 'brdrhair') this.side.sizeEighthPoints = eighthPoints(2);
		} else if (word === 'brdrw' && value !== undefined && value >= 0 && value <= 255)
			this.side.sizeEighthPoints = eighthPoints(Math.round((value * 8) / 20));
		else if (word === 'brsp' && value !== undefined && value >= 0 && value <= 620)
			this.side.spacePoints = Math.round(value / 20);
		else if (word === 'brdrsh') this.side.shadow = value !== 0;
		else if (word === 'brdrcf') {
			const color = this.palette[value ?? 0];
			if (color) this.side.color = color;
		}
		return true;
	}
}

/** Only sides that were given a line (or an explicit none) are borders. */
export function givenBorders(borders: TableBorders | undefined): TableBorders | undefined {
	const given = Object.entries(borders ?? {}).filter(([, side]) => side?.style);
	return given.length ? (Object.fromEntries(given) as TableBorders) : undefined;
}

export interface RtfShading {
	/** `\clcbpat`, `\clcfpat`: colour table indexes; `\clshdng`: hundredths of a percent. */
	back?: number;
	fore?: number;
	amount?: number;
}

export function shadeCell(cell: TableCell, shading: RtfShading, palette: Palette): void {
	const back = palette[shading.back ?? 0];
	const fore = palette[shading.fore ?? 0];
	const percent = (shading.amount ?? 0) / 100;
	if (percent >= 97.5) {
		cell.shadingFill = fore ?? '#000000';
		return;
	}
	if (back) cell.shadingFill = back;
	if (percent < 2.5) return;
	const nearest = PATTERNS.reduce((best, item) =>
		Math.abs(item.amount - percent) < Math.abs(best.amount - percent) ? item : best,
	);
	const pattern = { pattern: nearest.pattern, ...(fore && { color: fore }) };
	if (isPercentageShading(pattern)) cell.percentageShading = pattern satisfies PercentageShading;
}

/** `\trrh`, `\trhdr` and `\trkeep`. */
export function rowProperty(row: TableRowProperties, { word, value }: RtfControl): boolean {
	switch (word) {
		case 'trrh':
			delete row.heightTwips;
			delete row.heightRule;
			if (value && Math.abs(value) <= 31680) {
				row.heightTwips = twips(Math.abs(value));
				row.heightRule = value < 0 ? 'exact' : 'atLeast';
			}
			return true;
		case 'trhdr':
			row.header = value !== 0;
			return true;
		case 'trkeep':
			row.cantSplit = value !== 0;
			return true;
		default:
			return false;
	}
}
