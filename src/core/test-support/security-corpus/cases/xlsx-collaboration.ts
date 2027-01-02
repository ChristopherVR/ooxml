import * as Y from 'yjs';

import { getCell } from '../../../xlsx/cells';
import { bindWorkbookSession, type WorkbookCollabHost } from '../../../xlsx/collab/bind';
import { sharedWorkbook } from '../../../xlsx/collab/schema';
import { createEditSession } from '../../../xlsx/edit/session';
import { loadXlsx } from '../../../xlsx/read/index';
import { loadSharedDrawings } from '../../../xlsx/share/late';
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

/** Where a report of two rows and two columns is. */
const at = (row: number) => ({ start: { row, col: 0 }, end: { row: row + 2, col: 1 } });
const orderOf = (sheets: Y.Map<unknown>, key: string): number =>
	Number((sheets.get(key) as Y.Map<Y.Map<unknown>>).get('props')!.get('order'));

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
		name: 'a rule, validation or comment a room peer wrote never stops a save',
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
				{ type: 'expression', formula: '1', style: { fill: {} } },
				{ type: 'expression', formula: '1', style: { fill: { pattern: 'solid' } } },
				{ type: 'expression', formula: '1', style: {} },
				{
					type: 'dataBar',
					min: { type: 'min' },
					max: { type: 'max' },
					color: { rgb: 'FF000000' },
					extensionId: 'x',
					extensionXml: '<',
				},
			];
			const area = [{ start: cell, end: cell }];
			const validations = [
				{ ranges: area, type: 'list', formula1: 1 },
				{ ranges: area, type: 'whole', formula1: '1', extensionXml: '<' },
			];
			doc.transact(() => {
				for (const [i, rule] of rules.entries())
					parts.cf.set(`${sheet}/x${i}`, {
						i,
						d: { ranges: area, rules: [{ priority: 1, ...rule }] },
					});
				for (const [i, d] of validations.entries()) parts.dv.set(`${sheet}/x${i}`, { i, d });
				parts.comments.set(`${sheet}/A1`, {
					i: 0,
					d: { a: 'A1', author: 'a', text: 't', threaded: true, threadedXml: '<' },
				});
			});
			const bytes = await saveXlsx(edit.workbook);
			return {
				leftOut: leftOut.length,
				rules: edit.workbook.sheets[0]?.conditionalFormats.length,
				validations: edit.workbook.sheets[0]?.dataValidations.length,
				comments: edit.workbook.sheets[0]?.comments.length,
				saved: bytes.byteLength > 0,
			};
		},
		expected: { leftOut: 9, rules: 2, validations: 1, comments: 1, saved: true },
	},
	{
		name: 'a table, format, setting or report a room peer wrote never stops a load or a save',
		// Each of these threw while the room was read or the workbook was written.
		limits: { ms: 10_000, heapMb: 256 },
		async run() {
			const doc = new Y.Doc();
			const edit = createEditSession(createWorkbook({ sheets: ['Data', 'Summary'] }));
			['Kind', 'Sum', 'Fruit', '3'].forEach((text, n) =>
				edit.setCellInput(0, Math.floor(n / 2), n % 2, text),
			);
			const range = { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } };
			edit.createTable(0, range, true);
			const report = edit.createPivotTable(
				1,
				{ row: 0, col: 0 },
				{ source: 'Data!A1:B2', rowField: 'Kind', valueField: 'Sum' },
			);
			const errors: unknown[] = [];
			const leftOut: string[] = [];
			bindWorkbookSession(hostOf(doc), edit, {
				onError: (error) => errors.push(error),
				onLeftOut: (values) => leftOut.push(...values.map(({ part }) => part)),
			});
			edit.insertSlicer(1, { kind: 'pivot', pivot: report, field: 'Kind' });
			const { sheets, styles, parts } = sharedWorkbook(doc);
			const [data, summary] = [...sheets.keys()].sort((a, b) =>
				orderOf(sheets, a) < orderOf(sheets, b) ? -1 : 1,
			) as [string, string];
			const first = <T>(map: Y.Map<unknown>) => ([...map.values()][0] as { d: T }).d;
			const table = first<object>(parts.tables);
			const pivot = first<object>(parts.pivots);
			const slicer = first<{ cache: object }>(parts.slicers);
			const format = [...styles.values()][0] as { font: object };
			const all = (key: string, map: Y.Map<unknown>, from: object, changes: object[]) =>
				changes.forEach((change, n) =>
					map.set(`${key}/x${n}`, { i: n + 5, d: { ...from, ...change } }),
				);
			doc.transact(() => {
				all(data, parts.tables, table, [
					{ columns: [null, null] },
					{ columns: [[], []] },
					{ columns: [{ name: 1 }, { name: {} }] },
					{ styleName: null },
				]);
				all(summary, parts.pivots, pivot, [
					{ name: 'P0', layout: 'wide' },
					{ name: 'P1', secondRowField: null },
					{ name: 'P2', dateGroups: [null] },
					// These have the shape of a report. The first has no source any more, and the second no
					// layout: it is drawn and not saved.
					{ name: 'Q0', source: 'Nowhere!A1:B2', location: at(10) },
					{ name: 'Q1', rowField: 'Nowhere', location: at(20) },
				]);
				all(summary, parts.slicers, slicer, [
					{ name: 'S', cache: { ...slicer.cache, pivots: new Array(1) } },
				]);
				[
					{ ...format, fill: {} },
					{ ...format, font: { ...format.font, color: null } },
					{ ...format, font: { ...format.font, size: null } },
					{ ...format, font: { ...format.font, size: [1] } },
				].forEach((style, n) => styles.set(`x${n}`, style));
				const cells = (sheets.get(data) as Y.Map<Y.Map<unknown>>).get('cells')!;
				for (let n = 0; n < 4; n++) cells.set(`D${n + 1}`, { v: n, t: 'n', s: `x${n}` });
				const [props, others] = [data, summary].map((key) =>
					(sheets.get(key) as Y.Map<Y.Map<unknown>>).get('props')!,
				) as [Y.Map<unknown>, Y.Map<unknown>];
				props.set('page', { printArea: 'A1' });
				// A setting with the name of something every object has.
				others.set('page', { toString: 'A1' });
				props.set('af', { range: { start: { row: 5, col: 0 }, end: { row: 0, col: 0 } } });
				props.set('tab', { rgb: {} });
			});
			const unsaved: string[] = [];
			const saved = await loadXlsx(
				await saveXlsx(edit.workbook, { onPivotsLeftOut: (names) => unsaved.push(...names) }),
			);
			return {
				errors: errors.length,
				leftOut: [...new Set(leftOut)].sort(),
				tables: saved.sheets[0]?.tables.length,
				slicers: saved.slicers?.slicers.length,
				reports: saved.sheets[1]?.pivotTables?.map(({ name }) => name === report),
				carried: saved.sheets[1]?.carriedPivots?.length,
				values: [0, 1, 2, 3].map((row) => getCell(saved.sheets[0]!, row, 3)?.value),
				unsaved,
			};
		},
		expected: {
			errors: 0,
			leftOut: ['pivots', 'settings', 'slicers', 'tables'],
			tables: 1,
			slicers: 1,
			reports: [true],
			carried: 1,
			values: [0, 1, 2, 3],
			unsaved: ['Q1'],
		},
	},
	{
		name: 'slicers of one name in a room are bounded for the workbook and named in one pass',
		// Each was numbered from 1 again, after a look at the markup of all before it.
		limits: { ms: 5_000, heapMb: 256 },
		run() {
			const doc = new Y.Doc();
			const edit = createEditSession(createWorkbook({ sheets: ['Data', 'Other'] }));
			['Kind', 'Sum', 'Fruit', '3'].forEach((text, n) =>
				edit.setCellInput(0, Math.floor(n / 2), n % 2, text),
			);
			const range = { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } };
			const { name: table } = edit.createTable(0, range, true);
			const errors: unknown[] = [];
			bindWorkbookSession(hostOf(doc), edit, { onError: (error) => errors.push(error) });
			for (const column of ['Kind', 'Sum']) edit.insertSlicer(0, { kind: 'table', table, column });
			const { sheets, parts } = sharedWorkbook(doc);
			const keys = [...sheets.keys()];
			const known = [...parts.slicers.values()] as { d: { cache: object } }[];
			doc.transact(() => {
				for (let n = 0; n < 20_000; n++) {
					const { d } = known[(n >> 1) % 2]!;
					const entry = { ...d, name: 'S', cache: { ...d.cache, name: 'A' } };
					parts.slicers.set(`${keys[n % keys.length]}/x${n}`, { i: n + 10, d: entry });
				}
			});
			const { slicers = [], caches = [] } = edit.workbook.slicers ?? {};
			return {
				errors: errors.length,
				slicers: new Set(slicers.map(({ name }) => name)).size,
				caches: caches.map(({ name }) => name).sort(),
			};
		},
		expected: {
			errors: 0,
			slicers: 1024,
			caches: ['A', 'A_1', 'Slicer_Kind', 'Slicer_Sum'],
		},
	},
	{
		name: 'a defined name a room peer wrote stays one element of the saved workbook part',
		// The attributes of a name were written with the names a peer gave them.
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const doc = new Y.Doc();
			const edit = createEditSession(createWorkbook({ sheets: ['Sheet1'] }));
			const leftOut: string[] = [];
			bindWorkbookSession(hostOf(doc), edit, {
				onLeftOut: (values) => leftOut.push(...values.map(({ part }) => part)),
			});
			const { names } = sharedWorkbook(doc);
			doc.transact(() => {
				names.set('!fine', { n: 'Fine', f: '1', x: { 'help="" hidden="1"><x a': '', help: 'T' } });
				names.set('!a1', { n: 'A1', f: '1' });
				names.set('!r1c1', { n: 'R1C1', f: '1' });
				names.set('!b\uffff', { n: 'b\uffff', f: '1' });
				names.set('!other', { n: 'Fine', f: '2' });
			});
			const saved = await loadXlsx(await saveXlsx(edit.workbook));
			return { leftOut, names: saved.definedNames };
		},
		expected: {
			leftOut: ['names', 'names', 'names', 'names'],
			names: [{ name: 'Fine', formula: '1', extra: { help: 'T' } }],
		},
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
	{
		name: 'one drawing of a room never keeps the cells from being read, nor empties the room',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const doc = new Y.Doc();
			const author = createEditSession(createWorkbook({ sheets: ['Sheet1'] }));
			for (let row = 0; row < 5; row++) author.setCellValue(0, row, 0, row);
			bindWorkbookSession(hostOf(doc), author);
			const { sheets, parts } = sharedWorkbook(doc);
			const [sheet] = [...sheets.keys()];
			const from = { row: 1, col: 1, rowOffset: 0, colOffset: 0 };
			doc.transact(() => {
				parts.linked.set(`${sheet}/x`, {
					kind: 'linked',
					url: 'https://pictures.test/a.png',
					id: ['cNvPr', { name: 'A', descr: 'see xmlns:xdr= here' }],
					look: ['spPr', 0],
				});
				parts.linked.set(`${sheet}/x@`, { i: 0, a: { from, ext: { cx: 9525, cy: 9525 } } });
			});
			await loadSharedDrawings();
			const other = new Y.Doc();
			Y.applyUpdate(other, Y.encodeStateAsUpdate(doc));
			const joiner = createEditSession(createWorkbook({ sheets: ['Sheet1'] }));
			const errors: unknown[] = [];
			bindWorkbookSession(hostOf(other), joiner, { onError: (error) => errors.push(error) });
			joiner.insertRows(0, 0, 1);
			Y.applyUpdate(doc, Y.encodeStateAsUpdate(other, Y.encodeStateVector(doc)));
			return {
				errors: errors.length,
				drawings: joiner.workbook.sheets[0]!.drawings.length,
				cells: [1, 2, 3, 4, 5].map((row) => getCell(author.workbook.sheets[0]!, row, 0)?.value),
			};
		},
		expected: { errors: 0, drawings: 1, cells: [0, 1, 2, 3, 4] },
	},
	{
		name: 'a value of a room that no text can be made of never locks the workbook',
		// Both threw in the read of every peer, which then refused edits and saves for good.
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const results: unknown[] = [];
			for (const hostile of ['defaultStyle', 'fonts']) {
				const doc = new Y.Doc();
				bindWorkbookSession(hostOf(doc), createEditSession(createWorkbook()));
				const { meta, look } = sharedWorkbook(doc);
				if (hostile === 'fonts') look.set('fonts', ['a', 10n]);
				else meta.set('defaultStyle', { toString: 1 } as never);
				const errors: unknown[] = [];
				const joiner = createEditSession(createWorkbook());
				const room = bindWorkbookSession(hostOf(doc), joiner, {
					onError: (error) => errors.push(error),
				});
				joiner.setCellValue(0, 0, 0, 'typed');
				const saved = await saveXlsx(joiner.workbook);
				results.push([errors.length, saved.byteLength > 0, room.undo()]);
			}
			return results;
		},
		expected: [
			[0, true, true],
			[0, true, true],
		],
	},
];
