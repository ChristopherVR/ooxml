import * as Y from 'yjs';

import { bindWorkbookSession, type WorkbookCollabHost } from '../../../xlsx/collab/bind';
import { sharedWorkbook } from '../../../xlsx/collab/schema';
import { createEditSession } from '../../../xlsx/edit/session';
import { createWorkbook } from '../../../xlsx/workbook';
import { saveXlsx } from '../../../xlsx/write/index';
import type { SecurityCase } from '../case';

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
			const view = (id: string, filter: object) => {
				const filters = [{ id: 'f', columns: [{ offset: 0 }], ...filter }];
				parts.views.set(`${sheet}/${id}`, { i: 0, d: { id, name: id, filters } });
			};
			doc.transact(() => {
				view('criteria', { tableId: 9 });
				view('values', { tableId: 9, columns: [{ offset: 0, values: 5 }] });
				view('table', { tableId: 9, columns: [{ offset: 0, values: ['x'] }] });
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
			views: [{ id: 'table', name: 'table', filters: [] }],
			saved: true,
		},
	},
];
