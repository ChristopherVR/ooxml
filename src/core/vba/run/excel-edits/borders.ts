// Range.Borders, its Border objects and BorderAround. An edge belongs to both cells it lies
// between: setting one side drops what the neighbour stores for it, and reading falls back to it.
import { MAX_COL, MAX_ROW, type CellRange } from '../../../xlsx/address';
import { effectiveStyleId } from '../../../xlsx/layout/cell-view';
import { resolveColor } from '../../../xlsx/layout/colors';
import type { Border, BorderEdge, BorderStyle, Color } from '../../../xlsx/model';
import type { StylePatch } from '../../../xlsx/styles';
import { parseArgbHex } from '../../../color/hex-rgb';
import { paletteIndex } from '../excel/interior';
import type { ExcelSheetEdit } from '../excel-extras';
import { UNSET } from '../excel-font-values';
import { color as rgb } from '../excel-format-values';
import { VbaHostError, type VbaHostHandler, type VbaHostObjects } from '../host-objects';
import { officeLong } from '../office';
import type { VbaWorksheetPort } from '../office-excel';
import type { VbaHostClass } from '../protocol';
import type { VbaWireObject, VbaWireValue } from '../wire';
import { code, double, given, NULL, TRUE } from './arguments';
import {
	formatEach,
	formattable,
	meet,
	open,
	together,
	visited,
	wholeColumns,
	wholeRows,
} from './edit';
import { themeIndex, tintOf } from './fonts';
import { method, properties, reading } from './members';
import { usedRange } from '../../../xlsx/cells';

const NONE = -4142;
const AUTOMATIC = -4105;
const MEDIUM = -4138;
const FIELDS = 'LineStyle Weight Color ColorIndex ThemeColor TintAndShade';

/** The stored styles by XlLineStyle and XlBorderWeight; the first weight is the style's own. */
const lines = new Map<number, [number, BorderStyle][]>([
	[
		1,
		[
			[2, 'thin'],
			[1, 'hair'],
			[MEDIUM, 'medium'],
			[4, 'thick'],
		],
	],
	[
		-4115,
		[
			[2, 'dashed'],
			[MEDIUM, 'mediumDashed'],
		],
	],
	[
		4,
		[
			[2, 'dashDot'],
			[MEDIUM, 'mediumDashDot'],
		],
	],
	[
		5,
		[
			[2, 'dashDotDot'],
			[MEDIUM, 'mediumDashDotDot'],
		],
	],
	[-4118, [[2, 'dotted']]],
	[-4119, [[4, 'double']]],
	[13, [[MEDIUM, 'slantDashDot']]],
]);

export const borderConstants = {
	xlDiagonalDown: 5,
	xlDiagonalUp: 6,
	xlEdgeLeft: 7,
	xlEdgeTop: 8,
	xlEdgeBottom: 9,
	xlEdgeRight: 10,
	xlInsideVertical: 11,
	xlInsideHorizontal: 12,
	xlNone: NONE,
	xlAutomatic: AUTOMATIC,
	xlLineStyleNone: NONE,
	xlContinuous: 1,
	xlDash: -4115,
	xlDashDot: 4,
	xlDashDotDot: 5,
	xlDot: -4118,
	xlDouble: -4119,
	xlSlantDashDot: 13,
	xlHairline: 1,
	xlThin: 2,
	xlMedium: MEDIUM,
	xlThick: 4,
};

export const borderClasses: VbaHostClass[] = [
	{
		name: 'Borders',
		defaultMember: 'Item',
		members: [
			{ name: 'Item', get: true, params: ['Index'], required: 1 },
			reading('Count'),
			...properties(`${FIELDS} Value`),
			reading('Parent'),
			reading('Application'),
		],
	},
	{
		name: 'Border',
		members: [...properties(FIELDS), reading('Parent'), reading('Application')],
	},
];

export const borderMembers = [
	reading('Borders', 'Index'),
	method('BorderAround', 'LineStyle Weight ColorIndex Color ThemeColor'),
];

type Side = 'left' | 'right' | 'top' | 'bottom';
type Slot = Side | 'diagonalDown' | 'diagonalUp';
type Change = (edge: BorderEdge | undefined) => BorderEdge | undefined;
/** Cells whose `slot` one Border object stands for. */
interface Strip {
	readonly area: CellRange;
	readonly slot: Slot;
}

const opposite = { left: 'right', right: 'left', top: 'bottom', bottom: 'top' } as const;
const steps = { left: [0, -1], right: [0, 1], top: [-1, 0], bottom: [1, 0] } as const;
/** The Borders of a range as a whole: its edges and inside lines, never the diagonals. */
const ALL = [7, 8, 9, 10, 11, 12];

const describe = (style: BorderStyle): [number, number] => {
	for (const [line, weights] of lines)
		for (const [weight, name] of weights) if (name === style) return [line, weight];
	return [1, 2];
};
const styleOf = (line: number, weight: number) =>
	lines.get(line)?.find(([own]) => own === weight)?.[1];

function change(field: string, value: VbaWireValue): Change {
	switch (field) {
		case 'LineStyle':
		case 'Value': {
			const asked = code(value);
			if (asked === NONE || asked === 0) return () => undefined;
			const line = asked === 2 ? -4115 : asked;
			const own = lines.get(line)?.[0]![1];
			if (!own) throw new VbaHostError(1004);
			return (edge) => ({
				...edge,
				style: (edge && styleOf(line, describe(edge.style)[1])) ?? own,
			});
		}
		case 'Weight': {
			const asked = code(value);
			const weight = asked === 3 ? MEDIUM : asked;
			const continuous = styleOf(1, weight);
			if (!continuous) throw new VbaHostError(1004);
			return (edge) => ({
				...edge,
				style: (edge && styleOf(describe(edge.style)[0], weight)) ?? continuous,
			});
		}
		case 'TintAndShade': {
			const tint = tintOf(value);
			return (edge) =>
				edge?.color && !edge.color.auto
					? { ...edge, color: { ...edge.color, tint } }
					: (edge ?? { style: 'thin', color: { auto: true } });
		}
		default: {
			const color = colorFor(field, value);
			return (edge) => ({ style: edge?.style ?? 'thin', color });
		}
	}
}

function colorFor(field: string, value: VbaWireValue): Color {
	if (field === 'Color') return rgb(value, false);
	if (field === 'ThemeColor') return { theme: themeIndex(value) };
	const index = code(value);
	if (index === 0 || index === AUTOMATIC || index === NONE) return { auto: true };
	if (index < 1 || index > 56) throw new VbaHostError(1004);
	return { indexed: index + 7 };
}

const edgeOf = (border: Border | undefined, slot: Slot): BorderEdge | undefined =>
	slot === 'diagonalDown' || slot === 'diagonalUp'
		? border?.[slot]
			? border.diagonal
			: undefined
		: border?.[slot];

function patchOf(border: Border, slot: Slot, edge: BorderEdge | undefined): StylePatch {
	if (slot !== 'diagonalDown' && slot !== 'diagonalUp')
		return { border: { [slot]: edge ?? UNSET } };
	const other = slot === 'diagonalDown' ? border.diagonalUp : border.diagonalDown;
	// Both diagonals of a cell share one line.
	return {
		border: { [slot]: !!edge || UNSET, ...((edge || !other) && { diagonal: edge ?? UNSET }) },
	};
}

/** The strips of cells one Borders index covers. Whole rows and columns take inside lines whole. */
function strips(areas: readonly CellRange[], index: number): Strip[] {
	return areas.flatMap((area): Strip[] => {
		const { start, end } = area;
		const cut = (rows: [number, number], cols: [number, number], slot: Slot): Strip => ({
			area: { start: { row: rows[0], col: cols[0] }, end: { row: rows[1], col: cols[1] } },
			slot,
		});
		const rows: [number, number] = [start.row, end.row];
		const cols: [number, number] = [start.col, end.col];
		switch (index) {
			case 1:
				return [{ area, slot: 'left' }];
			case 2:
				return [{ area, slot: 'right' }];
			case 3:
				return [{ area, slot: 'top' }];
			case 4:
				return [{ area, slot: 'bottom' }];
			case 5:
				return [{ area, slot: 'diagonalDown' }];
			case 6:
				return [{ area, slot: 'diagonalUp' }];
			case 7:
				return [cut(rows, [start.col, start.col], 'left')];
			case 8:
				return [cut([start.row, start.row], cols, 'top')];
			// The last row and column of the sheet hold no line of a whole column or row: a cell stored
			// there would stretch the used range over everything.
			case 9:
				return wholeColumns(area) ? [] : [cut([end.row, end.row], cols, 'bottom')];
			case 10:
				return wholeRows(area) ? [] : [cut(rows, [end.col, end.col], 'right')];
			case 11:
				if (start.col === end.col) return [];
				if (wholeRows(area))
					return [
						{ area, slot: 'right' },
						{ area, slot: 'left' },
					];
				return [
					cut(rows, [start.col, end.col - 1], 'right'),
					cut(rows, [start.col + 1, end.col], 'left'),
				];
			case 12:
				if (start.row === end.row) return [];
				if (wholeColumns(area))
					return [
						{ area, slot: 'bottom' },
						{ area, slot: 'top' },
					];
				return [
					cut([start.row, end.row - 1], cols, 'bottom'),
					cut([start.row + 1, end.row], cols, 'top'),
				];
			default:
				throw new VbaHostError(1004);
		}
	});
}

const beside = ({ start, end }: CellRange, side: Side): CellRange | undefined => {
	const [row, col] = steps[side];
	const moved = {
		start: { row: start.row + row, col: start.col + col },
		end: { row: end.row + row, col: end.col + col },
	};
	return meet(moved, { start: { row: 0, col: 0 }, end: { row: MAX_ROW, col: MAX_COL } });
};

/** Changes one strip: takes over what the neighbours store for the shared edge, then clears it. */
function draw(edit: ExcelSheetEdit, { area, slot }: Strip, next: Change, inside: boolean): void {
	const set = () =>
		formatEach(edit, [area], ({ border }) => {
			const before = edgeOf(border, slot);
			const after = next(before);
			return !before && !after ? undefined : patchOf(border, slot, after);
		});
	if (slot === 'diagonalDown' || slot === 'diagonalUp' || inside) return set();
	const near = beside(area, slot);
	const other = opposite[slot];
	const { sheet, book, session, index } = edit;
	const taken = new Map<string, { edge: BorderEdge; ranges: CellRange[] }>();
	// The neighbour's own lines, where this side has none.
	const part = near && meet(visited(edit, near) ?? near, usedRange(sheet));
	if (part)
		for (let row = part.start.row; row <= part.end.row; row++)
			for (let col = part.start.col; col <= part.end.col; col++) {
				const edge = book.styles[effectiveStyleId(sheet, row, col)]?.border[other];
				if (!edge) continue;
				const [down, right] = steps[other];
				const own = { row: row + down, col: col + right };
				if (book.styles[effectiveStyleId(sheet, own.row, own.col)]?.border[slot]) continue;
				const key = JSON.stringify(edge);
				const list = taken.get(key) ?? { edge, ranges: [] };
				list.ranges.push({ start: own, end: own });
				taken.set(key, list);
			}
	for (const { edge, ranges } of taken.values())
		session.applyStyle(index, ranges, { border: { [slot]: edge } });
	set();
	if (near)
		formatEach(edit, [near], ({ border }) =>
			border[other] ? { border: { [other]: UNSET } } : undefined,
		);
}

function edgeAt(sheet: VbaWorksheetPort, { area, slot }: Strip): BorderEdge | undefined {
	const at = (row: number, col: number) => sheet.cellStyle!(row, col).style.border;
	const { row, col } = area.start;
	const own = edgeOf(at(row, col), slot);
	if (own || slot === 'diagonalDown' || slot === 'diagonalUp') return own;
	const near = beside({ start: area.start, end: area.start }, slot);
	return near && at(near.start.row, near.start.col)?.[opposite[slot]];
}

export function rangeBorders(
	context: { objects: VbaHostObjects; application(): VbaWireObject },
	sheet: VbaWorksheetPort,
	areas: readonly CellRange[],
	parent: () => VbaWireObject,
) {
	const write = (indexes: readonly number[], changes: readonly Change[]) => {
		const edit = open(sheet);
		formattable(edit, areas);
		together(edit, () => {
			for (const index of indexes)
				for (const strip of strips(areas, index))
					for (const next of changes) draw(edit, strip, next, index === 11 || index === 12);
		});
	};
	const read = (indexes: readonly number[], field: string): VbaWireValue => {
		if (!sheet.cellStyle) throw new VbaHostError(438);
		const all = indexes.flatMap((index) =>
			strips(areas, index)
				.slice(0, 1)
				.map((strip) => edgeAt(sheet, strip)),
		);
		const { theme } = sheet.cellStyle(areas[0]!.start.row, areas[0]!.start.col);
		const value = (edge: BorderEdge | undefined): number | undefined => {
			const color = edge?.color;
			switch (field) {
				case 'LineStyle':
				case 'Value':
					return edge ? describe(edge.style)[0] : NONE;
				case 'Weight':
					return edge ? describe(edge.style)[1] : 2;
				case 'Color': {
					const [r, g, b] = parseArgbHex(resolveColor(color, theme, '000000')!)!;
					return r | (g << 8) | (b << 16);
				}
				case 'ColorIndex':
					return edge ? paletteIndex(color ?? { auto: true }, theme) : NONE;
				case 'ThemeColor':
					return color?.theme === undefined ? undefined : color.theme + 1;
				default:
					return edge ? (color?.tint ?? 0) : undefined;
			}
		};
		const first = value(all[0]);
		// Excel reads lines of several colors as black, and the index of the first of them.
		if (field === 'Color' && all.some((edge) => value(edge) !== first)) return double(0);
		if (first === undefined) return NULL;
		if (field !== 'ColorIndex' && all.some((edge) => value(edge) !== first)) return NULL;
		return field === 'Color' || field === 'TintAndShade' ? double(first) : officeLong(first);
	};
	const handler = (indexes: readonly number[]): VbaHostHandler => ({
		get: (name, args) => {
			if (name === 'Parent') return parent();
			if (name === 'Application') return context.application();
			if (name === 'Count') return officeLong(6);
			if (name === 'Item') return border(args[0]);
			return read(indexes, name);
		},
		let: (name, _args, value) => write(indexes, [change(name, value)]),
	});
	const border = (index: VbaWireValue | undefined): VbaWireObject => {
		const position = code(index);
		// Refuses an unknown index when it is named, as Excel does.
		strips(areas, position);
		return context.objects.add('Border', handler([position]));
	};
	return {
		borders: (index: VbaWireValue | undefined) =>
			given(index) ? border(index) : context.objects.add('Borders', handler(ALL)),
		around([line, weight, index, color, theme]: readonly VbaWireValue[]): VbaWireValue {
			const named: [string, VbaWireValue | undefined][] = [
				['LineStyle', line],
				['Weight', weight],
				['ColorIndex', index],
				['Color', color],
				['ThemeColor', theme],
			];
			const asked = named.filter(([, value]) => given(value));
			// The line that results does not depend on what was there before.
			const edge = asked.reduce<BorderEdge | undefined>(
				(before, [field, value]) => change(field, value!)(before),
				undefined,
			);
			if (asked.length) write([7, 8, 9, 10], [() => edge]);
			return TRUE;
		},
	};
}
