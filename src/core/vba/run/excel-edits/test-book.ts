// A workbook of two sheets behind the ports of `excelVbaHost`, for the tests of this folder.
import { formatRange, rangeContains, rangesIntersect, type CellRange } from '../../../xlsx/address';
import { getCell, usedRange } from '../../../xlsx/cells';
import { createEditSession } from '../../../xlsx/edit/session';
import { currentRegion } from '../../../xlsx/edit/filter';
import { mergeWouldDiscard } from '../../../xlsx/edit/merge';
import { cellRange } from '../../../xlsx/edit/range-math';
import { effectiveStyleId } from '../../../xlsx/layout/cell-view';
import { styleAt } from '../../../xlsx/styles';
import { createWorkbook } from '../../../xlsx/workbook';
import type { Worksheet } from '../../../xlsx/model';
import { excelHostExtras } from '../excel/index';
import { VbaHostError, VbaHostObjects } from '../host-objects';
import { excelVbaHost, type VbaWorksheetPort } from '../office-excel';
import { VbaRunner } from '../runner';
import { channel } from '../test-channel';
import { excelEditExtras } from './index';

type Session = ReturnType<typeof createEditSession>;

export interface TestBookOptions {
	seed?(session: Session): void;
	/** Handlers in ThisWorkbook and in the module of the first sheet. */
	readonly thisWorkbook?: string;
	readonly sheet?: string;
	/** The editor refuses changes: a read-only, shared or replaced workbook. */
	readonly refuses?: boolean;
}

export async function runInBook(body: string, options: TestBookOptions = {}) {
	const workbook = createWorkbook({ sheets: ['Sheet1', 'Data'] });
	workbook.sheets.forEach((sheet, i) => (sheet.codeName = `Sheet${i + 1}`));
	const session = createEditSession(workbook);
	options.seed?.(session);
	let shown = 0;
	let selected: readonly CellRange[] = [cellRange(0, 0)];
	let generation = session.calc.generation();
	let heard = generation;
	// The editor passes over an edit that kept every value, unless earlier ones are to be announced.
	session.onChange((change) => {
		const now = session.calc.generation();
		if (change.valuesKept && heard === generation) generation = now;
		heard = now;
	});
	const indexOf = (sheet: Worksheet) => {
		const index = workbook.sheets.indexOf(sheet);
		if (index < 0 || options.refuses) throw new VbaHostError(1004);
		return index;
	};
	/** Excel changes no part of a merged cell. */
	const whole = (sheet: Worksheet, range: CellRange) => {
		for (const merge of sheet.merges)
			if (
				rangesIntersect(merge, range) &&
				(!rangeContains(range, merge.start) || !rangeContains(range, merge.end))
			)
				throw new VbaHostError(1004);
	};
	const port = (sheet: Worksheet): VbaWorksheetPort => ({
		identity: sheet,
		get name() {
			return sheet.name;
		},
		...(sheet.codeName ? { codeName: sheet.codeName } : {}),
		get index() {
			return workbook.sheets.indexOf(sheet) + 1;
		},
		get state() {
			return sheet.state;
		},
		rename(name) {
			try {
				session.renameSheet(indexOf(sheet), name);
			} catch {
				throw new VbaHostError(1004);
			}
		},
		groups: (range, kind) =>
			kind === 'merge'
				? sheet.merges.filter((merge) => rangesIntersect(merge, range))
				: session.arrayFormulas!(indexOf(sheet), range),
		merge(range, mode) {
			const index = indexOf(sheet);
			whole(sheet, range);
			if (mode === 'unmerge') return session.unmerge(index, range);
			if (mergeWouldDiscard(sheet, range, mode)) throw new VbaHostError(1004);
			session.merge(index, range, mode);
		},
		edit: () => ({ session, index: indexOf(sheet), sheet, book: workbook }),
		batch: (apply) => session.batch('VBA', apply),
		activate: () => void (shown = indexOf(sheet)),
		select: (_range, _activate, areas = []) => void (selected = areas),
		usedRange: () => usedRange(sheet),
		currentRegion: (cell) => currentRegion(sheet, cell, 100_000),
		cellStyle: (row, col) => ({
			style: styleAt(workbook, effectiveStyleId(sheet, row, col)),
			defaultFont: styleAt(workbook, 0).font,
			theme: workbook.theme,
		}),
		applyStyle: (range, patch) => session.applyStyle(indexOf(sheet), [range], patch),
		numberFormat: (row, col) =>
			styleAt(workbook, effectiveStyleId(sheet, row, col)).numFmt ?? 'General',
		setNumberFormat: (range, numFmt) => session.applyStyle(indexOf(sheet), [range], { numFmt }),
		formula: (row, col) => getCell(sheet, row, col)?.formula,
		read: (row, col) => getCell(sheet, row, col)?.value ?? null,
		write: (range, values) => session.setRangeValues(indexOf(sheet), range.start, values),
		clearContents: (range) => session.clearRange(indexOf(sheet), range, 'contents'),
	});
	const objects = new VbaHostObjects();
	const host = excelVbaHost({
		extras: { ...excelHostExtras, edits: excelEditExtras },
		name: () => 'Book.xlsm',
		activeSheet: () => shown,
		activeTab: () => shown,
		readOnly: () => !!options.refuses,
		selection: () => [...selected],
		sheets: () => workbook.sheets.map(port),
		calculated: (moved) => {
			const changed = session.calc.changedSince(generation);
			generation = heard = session.calc.generation();
			return workbook.sheets.filter((sheet, i) =>
				changed
					? changed.some(
							(area) =>
								area.sheet === i &&
								getCell(sheet, area.range.start.row, area.range.start.col)?.formula !== undefined,
						)
					: moved &&
						[...sheet.rows.values()].some((cells) =>
							[...cells.values()].some((c) => c.formula !== undefined),
						),
			);
		},
		edits: { sheets: (edit) => edit(), show: (index) => void (shown = index) },
	})(objects);
	const lines: string[] = [];
	const runner = new VbaRunner({
		objects,
		start: channel,
		debug: (line) => lines.push(line.trim()),
	});
	const documents = [
		['ThisWorkbook', 'Workbook', options.thisWorkbook ?? ''],
		['Sheet1', 'Worksheet', options.sheet ?? ''],
	] as const;
	try {
		const loaded = await runner.load({
			...host,
			documentObjects: documents.map(([module, cls]) => ({
				module,
				object: host.documentObject!(module, cls)!,
			})),
			modules: [
				...documents.map(([name, , source]) => ({ name, kind: 'document' as const, source })),
				{
					name: 'Main',
					kind: 'standard',
					source: `Option Explicit\nSub Edit()\n${body}\nEnd Sub`,
				},
			],
		});
		const result = await runner.run('Main.Edit');
		const [ws] = workbook.sheets;
		return {
			result,
			diagnostics: loaded.diagnostics,
			lines,
			session,
			workbook,
			ws: ws!,
			shown: () => shown,
			selected: () => selected.map(formatRange),
			value: (row: number, col: number, sheet = 0) =>
				getCell(workbook.sheets[sheet]!, row, col)?.value ?? null,
			formula: (row: number, col: number) => getCell(ws!, row, col)?.formula,
			style: (row: number, col: number) => styleAt(workbook, effectiveStyleId(ws!, row, col)),
		};
	} finally {
		runner.dispose();
	}
}

/** Runs each statement on its own and gives its error number, or 0. */
export async function errorsOf(statements: readonly string[], options?: TestBookOptions) {
	const { lines, result } = await runInBook(
		'On Error Resume Next\n' +
			statements.map((line) => `Err.Clear\n${line}\nDebug.Print Err.Number`).join('\n'),
		options,
	);
	if (!result.ok) throw new Error(result.error?.description ?? result.status);
	return lines.map(Number);
}
