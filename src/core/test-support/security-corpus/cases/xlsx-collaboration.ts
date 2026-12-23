import * as Y from 'yjs';

import { getCell } from '../../../xlsx/cells';
import { bindWorkbookSession, type WorkbookCollabHost } from '../../../xlsx/collab/bind';
import { sharedWorkbook } from '../../../xlsx/collab/schema';
import { createEditSession } from '../../../xlsx/edit/session';
import { createWorkbook } from '../../../xlsx/workbook';
import { saveXlsx } from '../../../xlsx/write/index';
import type { SecurityCase } from '../case';

const ID = '{00000000-0000-4000-8000-000000000001}';
const OTHER = '{00000000-0000-4000-8000-000000000002}';
const LAST = '{00000000-0000-4000-8000-000000000003}';

const hostOf = (doc: Y.Doc) =>
	({
		doc,
		synced: true,
		canWrite: () => true,
		on: () => () => undefined,
		updatePresence: () => undefined,
		peers: () => [],
	}) as unknown as WorkbookCollabHost;

export const cases: readonly SecurityCase[] = [
	{
		name: 'a sheet view a room peer wrote never stops a save',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const doc = new Y.Doc();
			const edit = createEditSession(createWorkbook({ sheets: ['Sheet1'] }));
			const leftOut: string[] = [];
			bindWorkbookSession(hostOf(doc), edit, {
				onLeftOut: (values) => leftOut.push(...values.map(({ part }) => part)),
			});
			const { sheets, parts } = sharedWorkbook(doc);
			const [sheet] = [...sheets.keys()];
			const view = (name: string, id: string, filter: object) => {
				const filters = [{ id: ID, columns: [{ offset: 0 }], ...filter }];
				parts.views.set(`${sheet}/${id}`, { i: 0, d: { id, name, filters } });
			};
			doc.transact(() => {
				view('criteria', ID, { tableId: 9 });
				view('values', OTHER, { tableId: 9, columns: [{ offset: 0, values: 5 }] });
				view('table', LAST, { tableId: 9, columns: [{ offset: 0, values: ['x'] }] });
			});
			const bytes = await saveXlsx(edit.workbook);
			return {
				leftOut,
				views: edit.workbook.sheets[0]?.namedSheetViews,
				saved: bytes.byteLength > 0,
			};
		},
		expected: {
			leftOut: ['views', 'views'],
			views: [{ id: LAST, name: 'table', filters: [] }],
			saved: true,
		},
	},
	{
		name: 'an item of a room that is no object is left out, and the others are read',
		limits: { ms: 5_000, heapMb: 256 },
		run() {
			const doc = new Y.Doc();
			const edit = createEditSession(createWorkbook({ sheets: ['Sheet1'] }));
			const errors: unknown[] = [];
			const leftOut: string[] = [];
			bindWorkbookSession(hostOf(doc), edit, {
				onError: (error) => errors.push(error),
				onLeftOut: (values) => leftOut.push(...values.map(({ part }) => part)),
			});
			const { sheets, parts } = sharedWorkbook(doc);
			const [sheet] = [...sheets.keys()];
			const lists = ['comments', 'cf', 'dv', 'links', 'tables', 'charts', 'pictures'] as const;
			doc.transact(() => {
				for (const list of lists) parts[list].set(`${sheet}/x`, { i: 0, d: null });
				parts.links.set(`${sheet}/B2`, { i: 1, d: { r: 'B2', location: 'A1' } });
			});
			return {
				errors: errors.length,
				leftOut: [...new Set(leftOut)].sort(),
				links: edit.workbook.sheets[0]?.hyperlinks.length,
			};
		},
		expected: {
			errors: 0,
			leftOut: ['cf', 'charts', 'comments', 'dv', 'links', 'pictures', 'tables'],
			links: 1,
		},
	},
	{
		name: 'a conditional rule a room peer wrote never stops a save',
		// Each of these threw while the workbook was written, for everybody and every save after.
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const doc = new Y.Doc();
			const edit = createEditSession(createWorkbook({ sheets: ['Sheet1'] }));
			edit.setCellInput(0, 0, 0, '1');
			const leftOut: string[] = [];
			bindWorkbookSession(hostOf(doc), edit, {
				onLeftOut: (values) => leftOut.push(...values.map(({ part }) => part)),
			});
			const { sheets, parts } = sharedWorkbook(doc);
			const [sheet] = [...sheets.keys()];
			const cell = { row: 0, col: 0 };
			const rules = [
				{ type: 'iconSet', formula: '1' },
				{ type: 'iconSet', iconSet: '3Arrows', thresholds: null },
				{ type: 'colorScale', colors: [] },
				{ type: 'dataBar', color: { rgb: 'FF000000' } },
				{ type: 'dataBar', min: {}, max: {}, color: {}, extensionId: 'x', extensionXml: '<' },
				{ type: 'expression', formula: '1', style: { numFmt: null } },
				{ type: 'expression', formula: '1', style: {} },
			];
			doc.transact(() => {
				for (const [i, rule] of rules.entries())
					parts.cf.set(`${sheet}/x${i}`, {
						i,
						d: { ranges: [{ start: cell, end: cell }], rules: [{ priority: 1, ...rule }] },
					});
			});
			const bytes = await saveXlsx(edit.workbook);
			return {
				leftOut: leftOut.length,
				rules: edit.workbook.sheets[0]?.conditionalFormats.length,
				saved: bytes.byteLength > 0,
			};
		},
		expected: { leftOut: 6, rules: 1, saved: true },
	},
	{
		name: 'a report location as large as the sheet is never walked after a merge',
		// The walk this replaced took 17 billion steps.
		limits: { ms: 2_000, heapMb: 96 },
		run() {
			const workbook = createWorkbook({ sheets: ['Data', 'Summary'] });
			const edit = createEditSession(workbook);
			['Kind', 'Sum', 'Fruit', '3', 'Veg', '4'].forEach((text, n) =>
				edit.setCellInput(0, Math.floor(n / 2), n % 2, text),
			);
			const name = edit.createPivotTable(
				1,
				{ row: 0, col: 0 },
				{ source: 'Data!A1:B3', rowField: 'Kind', valueField: 'Sum' },
			);
			const doc = new Y.Doc();
			doc.clientID = 2;
			const errors: unknown[] = [];
			bindWorkbookSession(hostOf(doc), edit, { onError: (error) => errors.push(error) });
			const peer = new Y.Doc();
			peer.clientID = 1; // The lower id loses the write made at the same moment.
			Y.applyUpdate(peer, Y.encodeStateAsUpdate(doc));
			const { pivots } = sharedWorkbook(peer).parts;
			const [key, entry] = [...pivots.entries()][0] as [string, { i: number; d: object }];
			const location = { start: { row: 0, col: 0 }, end: { row: 1_048_575, col: 16_383 } };
			pivots.set(key, { ...entry, d: { ...entry.d, location } });
			edit.updatePivotTable(1, name, { valueCaption: 'Total' });
			edit.setCellInput(1, 9, 3, 'mine');
			Y.applyUpdate(doc, Y.encodeStateAsUpdate(peer, Y.encodeStateVector(doc)));
			const sheet = edit.workbook.sheets[1]!;
			return {
				errors: errors.length,
				caption: sheet.pivotTables?.[0]?.valueCaption,
				first: getCell(sheet, 1, 0)?.value,
				typed: getCell(sheet, 9, 3)?.value,
			};
		},
		expected: { errors: 0, caption: 'Total', first: 'Fruit', typed: 'mine' },
	},
];
