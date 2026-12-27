/**
 * What a pasted table may say about itself. A copy carries its formatting as JSON in these
 * attributes; clipboard HTML comes from anywhere, so every value is read as hostile: only the
 * properties below come through, each of a known kind and within the sizes Word allows.
 */
import type { TableBorders, TableBorderSide, TableCellMargins, TableLook } from '../table-model';
import {
	isStBorder,
	isStTextDirection,
	isStThemeColor,
	isStVerticalJc,
	type StTextDirection,
	type StVerticalJc,
} from '../generated/wml-simple-types';
import { parseHexColor } from '../simple-types';
import { MAX_TABLE_COLUMNS } from '../table-grid';

export const TABLE_DATA = 'data-docx-table';
export const ROW_DATA = 'data-docx-row';
export const CELL_DATA = 'data-docx-cell';

/** 22 inches, the widest page and cell of Word, in twips. */
const LIMIT = 31_680;

export interface ClipboardTable {
	style?: string;
	look?: TableLook;
	layout?: 'fixed' | 'autofit';
	/** Column widths in twips; 0 where the source gave none. */
	grid?: number[];
	widthTwips?: number;
	/** A fraction of the text column. */
	widthPercent?: number;
	alignment?: 'left' | 'center' | 'right';
	indentTwips?: number;
	rightToLeft?: true;
	borders?: TableBorders;
	cellMargins?: TableCellMargins;
	/** `w:tblCellSpacing`: half the gap between cells, in twips; `nil` turns off the style's. */
	cellSpacing?: number | 'nil';
	/** What the table style gives, for a document that does not have the style. */
	styled?: Pick<ClipboardTable, 'alignment' | 'indentTwips' | 'cellMargins'>;
}

export interface ClipboardRow {
	heightTwips?: number;
	heightRule?: 'atLeast' | 'exact';
	header?: true;
	cantSplit?: true;
	gridBefore?: number;
	gridAfter?: number;
	widthBeforeTwips?: number;
	widthAfterTwips?: number;
}

export interface ClipboardCell {
	widthTwips?: number;
	widthPercent?: number;
	verticalAlign?: StVerticalJc;
	textDirection?: StTextDirection;
	shadingFill?: string;
	borders?: TableBorders;
	margins?: TableCellMargins;
	/** What the table style gives the cell, for a document that does not have the style. */
	styled?: Pick<ClipboardCell, 'verticalAlign' | 'shadingFill' | 'borders' | 'margins'>;
}

type Fields = Record<string, unknown>;
type Read<T> = (value: unknown) => T | undefined;

const isRecord = (value: unknown): value is Fields =>
	typeof value === 'object' && value !== null && !Array.isArray(value);
const whole =
	(min: number, max: number): Read<number> =>
	(value) =>
		typeof value === 'number' && Number.isFinite(value) && value >= min
			? Math.min(max, Math.round(value))
			: undefined;
const oneOf =
	<const T extends string>(...names: readonly T[]): Read<T> =>
	(value) =>
		names.find((name) => name === value);
const accepted =
	<T>(is: (value: unknown) => value is T): Read<T> =>
	(value) =>
		is(value) ? value : undefined;
const part: Read<number> = (value) =>
	typeof value === 'number' && value >= 0 && value <= 1 ? value : undefined;
const flag: Read<true> = (value) => (value === true ? true : undefined);
const fraction: Read<number> = (value) =>
	typeof value === 'number' && value > 0 && value <= 6 ? value : undefined;
const length = whole(0, LIMIT);
const width = whole(1, LIMIT);
/** As the model holds it: `#RRGGBB`, or `auto` where it says so. */
const colour: Read<string> = (value) =>
	typeof value === 'string' ? parseHexColor(value.replace(/^#/, '')) : undefined;

/** The entries of `value` that `readers` know and accept; undefined when none is left. */
function fields<T extends object>(
	value: unknown,
	readers: { [Key in keyof T]-?: Read<NonNullable<T[Key]>> },
): T | undefined {
	if (!isRecord(value)) return undefined;
	const out: Partial<T> = {};
	let found = false;
	for (const key of Object.keys(readers) as (keyof T & string)[]) {
		if (!Object.hasOwn(value, key)) continue;
		const read = readers[key](value[key]);
		if (read === undefined) continue;
		out[key] = read;
		found = true;
	}
	return found ? (out as T) : undefined;
}

const side: Read<TableBorderSide> = (value) =>
	fields<TableBorderSide>(value, {
		style: accepted(isStBorder),
		sizeEighthPoints: whole(0, 96) as Read<NonNullable<TableBorderSide['sizeEighthPoints']>>,
		color: (value) => (value === 'auto' ? undefined : colour(value)),
		themeColor: accepted(isStThemeColor),
		themeTint: part,
		themeShade: part,
		spacePoints: whole(0, 31),
		shadow: flag,
		art: () => undefined,
	});
const borders: Read<TableBorders> = (value) =>
	fields<TableBorders>(value, {
		top: side,
		bottom: side,
		left: side,
		right: side,
		insideH: side,
		insideV: side,
	});
const margins: Read<TableCellMargins> = (value) => {
	const read = length as Read<NonNullable<TableCellMargins['top']>>;
	return fields<TableCellMargins>(value, { top: read, bottom: read, left: read, right: read });
};
const place = {
	alignment: oneOf('left', 'center', 'right'),
	indentTwips: whole(-LIMIT, LIMIT),
	cellMargins: margins,
};
const bit: Read<boolean> = (value) => (typeof value === 'boolean' ? value : undefined);
const columns = whole(1, MAX_TABLE_COLUMNS);

/** The table properties of `value`, which any page may have written. */
export function readClipboardTable(value: unknown): ClipboardTable {
	return (
		fields<ClipboardTable>(value, {
			style: (id) => (typeof id === 'string' && id.length > 0 && id.length <= 253 ? id : undefined),
			look: (look) =>
				fields<TableLook>(look, {
					firstRow: bit,
					lastRow: bit,
					firstColumn: bit,
					lastColumn: bit,
					noHBand: bit,
					noVBand: bit,
				}),
			layout: oneOf('fixed', 'autofit'),
			grid: (grid) =>
				Array.isArray(grid) && grid.length > 0 && grid.length <= MAX_TABLE_COLUMNS
					? grid.map((each) => length(each) ?? 0)
					: undefined,
			widthTwips: width,
			widthPercent: fraction,
			...place,
			rightToLeft: flag,
			borders,
			cellSpacing: (value) => (value === 'nil' ? 'nil' : length(value)),
			styled: (styled) => fields<NonNullable<ClipboardTable['styled']>>(styled, place),
		}) ?? {}
	);
}

export function readClipboardRow(value: unknown): ClipboardRow {
	return (
		fields<ClipboardRow>(value, {
			heightTwips: width,
			heightRule: oneOf('atLeast', 'exact'),
			header: flag,
			cantSplit: flag,
			gridBefore: columns,
			gridAfter: columns,
			widthBeforeTwips: length,
			widthAfterTwips: length,
		}) ?? {}
	);
}

const look = {
	verticalAlign: accepted(isStVerticalJc),
	shadingFill: colour,
	borders,
	margins,
};

export function readClipboardCell(value: unknown): ClipboardCell {
	return (
		fields<ClipboardCell>(value, {
			...look,
			widthTwips: width,
			widthPercent: fraction,
			textDirection: accepted(isStTextDirection),
			styled: (styled) => fields<NonNullable<ClipboardCell['styled']>>(styled, look),
		}) ?? {}
	);
}

/** The JSON of one of the attributes above; undefined for one that is none, or far too long. */
export function parseClipboardData(text: string | null | undefined, longest = 20_000): unknown {
	if (!text || text.length > longest) return undefined;
	try {
		return JSON.parse(text);
	} catch {
		return undefined;
	}
}
