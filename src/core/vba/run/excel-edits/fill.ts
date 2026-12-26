// FillDown and its kin, AutoFill and Replace.
import { rangeContains, rangeSize, type CellRange } from '../../../xlsx/address';
import { joinAdjacent } from '../../../xlsx/edit/range-math';
import type { FindQuery } from '../../../xlsx/edit/types';
import { isDateFormat } from '../../../xlsx/numfmt/format';
import type { ExcelSheetEdit } from '../excel-extras';
import { VbaHostError } from '../host-objects';
import type { VbaWorksheetPort } from '../office-excel';
import type { VbaHostMember } from '../protocol';
import { excelInput } from '../excel-values';
import type { VbaWireValue } from '../wire';
import { code, flag, TRUE, unsupported } from './arguments';
import type { ClipboardHost } from './clipboard';
import {
	bounded,
	colsIn,
	fail,
	fromEdge,
	open,
	permitCells,
	permitMerges,
	rowsIn,
	together,
	TOO_LARGE,
	wholeColumns,
	wholeRows,
} from './edit';
import { method, type Member, type Members } from './members';

export const fillConstants = {
	xlFillDefault: 0,
	xlFillCopy: 1,
	xlFillSeries: 2,
	xlFillFormats: 3,
	xlFillValues: 4,
	xlFillDays: 5,
	xlFillWeekdays: 6,
	xlFillMonths: 7,
	xlFillYears: 8,
	xlLinearTrend: 9,
	xlGrowthTrend: 10,
	xlFlashFill: 11,
};

export const fillMembers: VbaHostMember[] = [
	...['FillDown', 'FillRight', 'FillUp', 'FillLeft'].map((name) => method(name)),
	method('AutoFill', 'Destination Type', 1),
	method(
		'Replace',
		'What Replacement LookAt SearchOrder MatchCase MatchByte SearchFormat ReplaceFormat FormulaVersion',
		2,
	),
];

const cut = (
	area: CellRange,
	change: Partial<Record<'top' | 'bottom' | 'left' | 'right', number>>,
) => ({
	start: { row: change.top ?? area.start.row, col: change.left ?? area.start.col },
	end: { row: change.bottom ?? area.end.row, col: change.right ?? area.end.col },
});

/** The first or last line of a range and all of it; one line alone takes the line beside it. */
function lineAndRange(area: CellRange, way: 'Down' | 'Right' | 'Up' | 'Left') {
	const { start, end } = area;
	const down = way === 'Down' || way === 'Up';
	const forward = way === 'Down' || way === 'Right';
	const axis = down ? 'row' : 'col';
	const [near, far] = down ? (['top', 'bottom'] as const) : (['left', 'right'] as const);
	let line = forward ? start[axis] : end[axis];
	let all = area;
	if (start[axis] === end[axis]) {
		line += forward ? -1 : 1;
		if (line < 0) throw new VbaHostError(1004);
		all = cut(area, { [forward ? near : far]: line });
	}
	return { source: cut(all, { [near]: line, [far]: line }), all };
}

/** What a fill of an area writes. The last line of a whole row or column lies past what is used. */
function fillable(
	edit: ExcelSheetEdit,
	area: CellRange,
	way: 'Down' | 'Right' | 'Up' | 'Left',
): CellRange | undefined {
	const part = fromEdge(edit, area);
	if (!part || part === area) return part;
	const along = way === 'Down' || way === 'Up' ? 'row' : 'col';
	if (along === 'row' ? !wholeColumns(area) : !wholeRows(area)) return part;
	if (way === 'Down' || way === 'Right') {
		// The first line alone is in use: Excel repeats it to the end of the sheet.
		if (part.start[along] === part.end[along]) throw fail(TOO_LARGE);
		return part;
	}
	const last = Math.min(part.end[along] + 1, area.end[along]);
	return { start: part.start, end: { ...part.end, [along]: last } };
}

/** A lane of one number, which only a series asked for by name counts on from. */
function countOn(edit: ExcelSheetEdit, source: CellRange, all: CellRange): void {
	const { session, index, sheet, book } = edit;
	const down = colsIn(source) === colsIn(all);
	const axis = down ? 'row' : 'col';
	const back = all.start[axis] < source.start[axis];
	const from = source.start[axis];
	const next = back ? from - 1 : from + 1;
	const lanes = down ? colsIn(source) : rowsIn(source);
	for (let lane = 0; lane < lanes; lane++) {
		const at = (i: number) =>
			down ? { row: i, col: source.start.col + lane } : { row: source.start.row + lane, col: i };
		const first = at(from);
		const cell = sheet.rows.get(first.row)?.get(first.col);
		if (!cell || cell.formula !== undefined || typeof cell.value !== 'number') continue;
		if (isDateFormat(book.styles[cell.styleId ?? 0]?.numFmt ?? 'General')) continue;
		const second = at(next);
		session.setRangeValues(index, second, [[cell.value + (back ? -1 : 1)]]);
		const pair = back ? { start: second, end: first } : { start: first, end: second };
		session.fill(index, pair, { start: at(all.start[axis]), end: at(all.end[axis]) }, 'auto');
	}
}

/** Repeats only the formats of the source. */
function fillFormats(edit: ExcelSheetEdit, source: CellRange, rest: CellRange): void {
	const { session, index } = edit;
	const down = colsIn(source) === colsIn(rest);
	const size = down ? rowsIn(source) : colsIn(source);
	const total = down ? rowsIn(rest) : colsIn(rest);
	const whole = total - (total % size);
	const piece = (from: number, count: number, of: CellRange) =>
		down
			? cut(of, { top: of.start.row + from, bottom: of.start.row + from + count - 1 })
			: cut(of, { left: of.start.col + from, right: of.start.col + from + count - 1 });
	if (whole)
		session.paste(index, piece(0, whole, rest), session.copy(index, source), { mode: 'formats' });
	if (whole < total)
		session.paste(
			index,
			piece(whole, total - whole, rest),
			session.copy(index, piece(0, total - whole, source)),
			{ mode: 'formats' },
		);
}

export function fills(
	host: ClipboardHost,
	sheet: VbaWorksheetPort,
	areas: readonly CellRange[],
): Members {
	const along = (way: 'Down' | 'Right' | 'Up' | 'Left'): Member => ({
		run() {
			const edit = open(sheet);
			bounded(edit, areas);
			const parts = areas.flatMap((area) => fillable(edit, area, way) ?? []);
			permitCells(edit, parts);
			permitMerges(edit, parts);
			const lanes = parts.map((part) => lineAndRange(part, way));
			together(edit, () => {
				for (const { source, all } of lanes) edit.session.fill(edit.index, source, all, 'copy');
			});
			if (parts.length) host.changed(sheet, areas);
			return TRUE;
		},
	});
	return {
		FillDown: along('Down'),
		FillRight: along('Right'),
		FillUp: along('Up'),
		FillLeft: along('Left'),
		AutoFill: {
			run([destination, type]) {
				const [source] = areas;
				const to = host.place(destination!);
				const [all] = to.areas;
				const same = (to.sheet.identity ?? to.sheet) === (sheet.identity ?? sheet);
				if (
					!source ||
					!all ||
					areas.length > 1 ||
					to.areas.length > 1 ||
					!same ||
					!rangeContains(all, source.start) ||
					!rangeContains(all, source.end) ||
					rangeSize(all) === rangeSize(source)
				)
					throw new VbaHostError(1004);
				const down = colsIn(source) === colsIn(all);
				if (!down && rowsIn(source) !== rowsIn(all)) throw new VbaHostError(1004);
				const kind = code(type, 0);
				if (kind < 0 || kind > 11) throw new VbaHostError(1004);
				if (kind > 3) throw unsupported(`Range.AutoFill with Type ${kind}`);
				const edit = open(sheet);
				bounded(edit, [all]);
				// What is filled lies before the source, after it, or on both sides.
				const axis = down ? 'row' : 'col';
				const [near, far] = down ? (['top', 'bottom'] as const) : (['left', 'right'] as const);
				const parts: CellRange[] = [];
				if (all.start[axis] < source.start[axis])
					parts.push(cut(all, { [far]: source.start[axis] - 1 }));
				if (all.end[axis] > source.end[axis])
					parts.push(cut(all, { [near]: source.end[axis] + 1 }));
				permitCells(edit, parts);
				permitMerges(edit, [source, ...parts]);
				if (kind === 3 && all.start[axis] < source.start[axis])
					throw unsupported('Range.AutoFill of formats up or to the left');
				together(edit, () => {
					for (const part of parts) {
						const before = part.start[axis] < source.start[axis];
						const target = cut(
							all,
							before ? { [far]: source.end[axis] } : { [near]: source.start[axis] },
						);
						if (kind === 3) fillFormats(edit, source, part);
						else {
							edit.session.fill(edit.index, source, target, kind === 1 ? 'copy' : 'auto');
							if (kind === 2 && source.start[axis] === source.end[axis])
								countOn(edit, source, target);
						}
					}
				});
				host.changed(sheet, parts);
				return TRUE;
			},
		},
		Replace: {
			run([what, replacement, lookAt, order, matchCase, matchByte, searchFormat, replaceFormat]) {
				if (flag(matchByte) || flag(searchFormat) || flag(replaceFormat))
					throw unsupported('Range.Replace with MatchByte, SearchFormat or ReplaceFormat');
				const spell = (value: VbaWireValue) => {
					const cell = excelInput(value);
					if (cell === null) return '';
					if (typeof cell === 'boolean') return cell ? 'TRUE' : 'FALSE';
					return typeof cell === 'object' ? cell.error : String(cell);
				};
				const asked = code(lookAt, 2);
				const by = code(order, 1);
				if ((asked !== 1 && asked !== 2) || (by !== 1 && by !== 2)) throw new VbaHostError(1004);
				const text = spell(what!);
				const instead = spell(replacement!);
				// Excel's own limit, which also bounds how fast repeated calls let text grow.
				if (text.length > 255 || instead.length > 255) throw new VbaHostError(5);
				const edit = open(sheet);
				bounded(edit, areas);
				if (text === '') {
					if (asked === 1) throw unsupported('Range.Replace of blank cells');
					return TRUE;
				}
				const queries = areas.map((range): FindQuery => ({
					text,
					sheet: edit.index,
					range,
					matchCase: flag(matchCase),
					wholeCell: asked === 1,
					lookIn: 'formulas',
					order: by === 2 ? 'columns' : 'rows',
				}));
				const found = queries.flatMap((query) => edit.session.findAll(query));
				if (!found.length) return TRUE;
				const cells = found.map((at): CellRange => ({ start: at, end: at }));
				permitCells(edit, cells);
				together(edit, () => {
					for (const query of queries) edit.session.replaceAll(query, instead);
				});
				// What depends on the cells is computed once they have changed, as in Excel.
				host.changed(sheet, joined(cells), true);
				return TRUE;
			},
		},
	};
}

/** The changed cells as at most 256 areas, or the box around them. */
function joined(cells: readonly CellRange[]): CellRange[] {
	let areas: CellRange[] = [];
	for (const { start, end } of cells) {
		areas = joinAdjacent(areas, {
			start: { row: start.row, col: start.col },
			end: { row: end.row, col: end.col },
		});
		if (areas.length > 256) {
			const rows = cells.map((cell) => cell.start.row);
			const cols = cells.map((cell) => cell.start.col);
			const least = (list: number[]) => list.reduce((a, b) => Math.min(a, b));
			const most = (list: number[]) => list.reduce((a, b) => Math.max(a, b));
			return [
				{
					start: { row: least(rows), col: least(cols) },
					end: { row: most(rows), col: most(cols) },
				},
			];
		}
	}
	return areas;
}
