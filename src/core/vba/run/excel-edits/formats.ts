// Alignment, protection, number format and cell style of a range, as `Selection` blocks of a
// recorded macro set them: whole rows and columns take them too.
import { rangesIntersect, type CellRange } from '../../../xlsx/address';
import type { Alignment } from '../../../xlsx/model';
import type { VbaHostMember } from '../protocol';
import { UNSET } from '../excel-font-values';
import { numeric } from '../excel-format-values';
import { commonProperty } from '../excel-values';
import { boundedAreas } from '../excel-areas';
import { VbaHostError } from '../host-objects';
import { officeLong } from '../office';
import type { VbaWorksheetPort } from '../office-excel';
import type { VbaWireValue } from '../wire';
import { boolean, choose, code, flag, NULL, text, unsupported } from './arguments';
import {
	bounded,
	format,
	formatEach,
	isLarge,
	keepProtection,
	open,
	permit,
	permitMerges,
	together,
} from './edit';
import { properties, property, type Members } from './members';

type CellFormat = ReturnType<NonNullable<VbaWorksheetPort['cellStyle']>>;
type Primitive = string | number | boolean;

/** A property every cell of a range agrees on, or Null as Excel gives for a mixed range. */
export function agreed(
	sheet: VbaWorksheetPort,
	areas: readonly CellRange[],
	read: (cell: CellFormat, row: number, col: number) => Primitive,
): Primitive | undefined {
	if (!sheet.cellStyle) throw new VbaHostError(438);
	boundedAreas(areas);
	const results = areas.map((area) =>
		commonProperty(area, (row, col) => read(sheet.cellStyle!(row, col), row, col)),
	);
	const first = results[0]!;
	if (!('v' in first) || results.some((next) => !('v' in next) || next.v !== first.v))
		return undefined;
	return first.v as Primitive;
}

const long = (value: Primitive | undefined): VbaWireValue =>
	value === undefined ? NULL : officeLong(Number(value));
const truth = (value: Primitive | undefined): VbaWireValue =>
	value === undefined ? NULL : boolean(!!value);

export const alignmentConstants = {
	xlGeneral: 1,
	xlLeft: -4131,
	xlCenter: -4108,
	xlRight: -4152,
	xlFill: 5,
	xlJustify: -4130,
	xlCenterAcrossSelection: 7,
	xlDistributed: -4117,
	xlTop: -4160,
	xlBottom: -4107,
	xlHAlignCenter: -4108,
	xlHAlignLeft: -4131,
	xlHAlignRight: -4152,
	xlHAlignGeneral: 1,
	xlVAlignTop: -4160,
	xlVAlignCenter: -4108,
	xlVAlignBottom: -4107,
	xlContext: -5002,
	xlLTR: -5003,
	xlRTL: -5004,
	xlHorizontal: -4128,
	xlVertical: -4166,
	xlUpward: -4171,
	xlDownward: -4170,
};

const horizontal = new Map<number, NonNullable<Alignment['horizontal']>>([
	[1, 'general'],
	[-4131, 'left'],
	[-4108, 'center'],
	[-4152, 'right'],
	[5, 'fill'],
	[-4130, 'justify'],
	[7, 'centerContinuous'],
	[-4117, 'distributed'],
]);
const vertical = new Map<number, NonNullable<Alignment['vertical']>>([
	[-4160, 'top'],
	[1, 'top'],
	[-4108, 'center'],
	[-4107, 'bottom'],
	[-4130, 'justify'],
	[-4117, 'distributed'],
]);
const reading = new Map([
	[-5002, 0],
	[1, 0],
	[-5003, 1],
	[-5004, 2],
]);
const codeFor = <T>(choices: ReadonlyMap<number, T>, value: T): number =>
	[...choices].find(([, name]) => name === value)?.[0] ?? 0;
/** The alignments an indent applies to; the others have none. */
const indents = new Set<Alignment['horizontal']>(['left', 'right', 'distributed']);

function rotation(value: number): number {
	if (value === -4166 || value === 255) return 255;
	const degrees = value === -4128 ? 0 : value === -4171 ? 90 : value === -4170 ? -90 : value;
	if (degrees < -90 || degrees > 90) throw new VbaHostError(1004);
	return degrees < 0 ? 90 - degrees : degrees;
}

function orientation(stored = 0): number {
	if (stored === 255) return -4166;
	if (stored === 0) return -4128;
	if (stored === 90) return -4171;
	if (stored === 180) return -4170;
	return stored > 90 ? 90 - stored : stored;
}

export const formatMembers: VbaHostMember[] = [
	...properties(
		'HorizontalAlignment VerticalAlignment Orientation AddIndent IndentLevel ShrinkToFit ReadingOrder',
	),
	...properties('WrapText NumberFormat Locked FormulaHidden MergeCells'),
	{ ...property('Style'), get: false },
];

export function formatting(sheet: VbaWorksheetPort, areas: readonly CellRange[]): Members {
	const read = (value: (alignment: Alignment) => Primitive) =>
		agreed(sheet, areas, ({ style }) => value(style.alignment ?? {}));
	const align = (alignment: Alignment) => format(open(sheet), areas, { alignment });
	const protect = (key: 'locked' | 'hidden') => ({
		let(value: VbaWireValue) {
			const edit = open(sheet);
			// The Protection tab stays closed on a protected sheet, whatever else it allows.
			permit(edit);
			format(edit, areas, { protection: { [key]: flag(value) } });
		},
	});
	return {
		HorizontalAlignment: {
			get: () => long(read((a) => codeFor(horizontal, a.horizontal ?? 'general'))),
			let(value) {
				const next = choose(code(value), horizontal);
				align({
					horizontal: next === 'general' ? UNSET : next,
					...(!indents.has(next) && { indent: UNSET }),
				});
			},
		},
		VerticalAlignment: {
			get: () => long(read((a) => codeFor(vertical, a.vertical ?? 'bottom'))),
			let(value) {
				const next = choose(code(value), vertical);
				align({ vertical: next === 'bottom' ? UNSET : next });
			},
		},
		Orientation: {
			get: () => long(read((a) => orientation(a.textRotation))),
			let: (value) => align({ textRotation: rotation(code(value)) || UNSET }),
		},
		IndentLevel: {
			get: () => long(read((a) => a.indent ?? 0)),
			let(value) {
				const indent = Math.trunc(numeric(value));
				if (indent < 0 || indent > 250) throw new VbaHostError(1004);
				formatEach(open(sheet), areas, ({ alignment }) => ({
					alignment: {
						indent: indent || UNSET,
						...(indent && !indents.has(alignment?.horizontal) && { horizontal: 'left' as const }),
					},
				}));
			},
		},
		ShrinkToFit: {
			get: () => truth(read((a) => !!a.shrinkToFit)),
			let: (value) => align({ shrinkToFit: flag(value) || UNSET }),
		},
		ReadingOrder: {
			get: () => long(read((a) => codeFor(reading, a.readingOrder ?? 0))),
			let: (value) => align({ readingOrder: choose(code(value), reading) || UNSET }),
		},
		// The recorder writes AddIndent = False with every alignment.
		AddIndent: {
			get: () => boolean(false),
			let(value) {
				if (flag(value)) throw unsupported('Range.AddIndent = True');
			},
		},
		Locked: protect('locked'),
		FormulaHidden: protect('hidden'),
		WrapText: {
			let(value, _args, base) {
				if (!isLarge(open(sheet), areas)) return base();
				align({ wrapText: flag(value) });
			},
		},
		NumberFormat: {
			let(value, _args, base) {
				if (!isLarge(open(sheet), areas)) return base();
				if (value.t !== 'string' || !/^[^\0-\x1f]{1,255}$/.test(value.v))
					throw new VbaHostError(1004);
				format(open(sheet), areas, { numFmt: value.v });
			},
		},
		// The recorder writes MergeCells = False with every alignment, also for whole columns.
		MergeCells: {
			let(value, _args, base) {
				const edit = open(sheet);
				if (flag(value) || !isLarge(edit, areas)) return base();
				permit(edit);
				permitMerges(edit, areas);
				const merged = areas.filter((area) =>
					edit.sheet.merges.some((merge) => rangesIntersect(merge, area)),
				);
				if (merged.length)
					together(edit, () => merged.forEach((area) => edit.session.unmerge(edit.index, area)));
			},
		},
		Style: {
			let(value) {
				const edit = open(sheet);
				permit(edit, 'formatCells');
				bounded(edit, areas);
				const name = text(value);
				together(edit, () =>
					keepProtection(edit, areas, () =>
						edit.session.applyCellStyle(edit.index, [...areas], name),
					),
				);
			},
		},
	};
}
