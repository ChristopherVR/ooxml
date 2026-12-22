import { describe, expect, it } from 'vitest';
import type { RemotePresence } from '../../collab/presence';
import { formatRange, parseRange } from '../address';
import { createWorkbook } from '../workbook';
import { resolveSelections, sanitizeXlsxPresence, type XlsxPresence } from './presence';
import { mapViewRows } from './view-rows';

/** Rows 2 to 5 shown in the order 5, 2, 4, 3 (1-based). */
function sorted() {
	const book = createWorkbook();
	book.sheets[0]!.activeNamedView = {
		id: 'v',
		defaults: [],
		orders: [{ range: parseRange('A2:B5')!, sourceRows: [4, 1, 3, 2] }],
	};
	return book;
}
const map = (ref: string, toDefault: boolean) =>
	mapViewRows(sorted().sheets[0], parseRange(ref)!, toDefault).map(formatRange);

describe('selections under a sorted sheet view', () => {
	it('maps the shown rows to the rows of Default and back', () => {
		expect(map('A2', true)).toEqual(['A5']);
		expect(map('A5', false)).toEqual(['A2']);
		// The part with the first selected row leads.
		expect(map('A2:B3', true)).toEqual(['A5:B5', 'A2:B2']);
		expect(map('A4:B5', true)).toEqual(['A3:B4']);
		// The header keeps its row.
		expect(map('A1:A2', true)).toEqual(['A1', 'A5']);
	});

	it('leaves a selection of the whole block or beside it as it is', () => {
		expect(map('A2:B5', true)).toEqual(['A2:B5']);
		expect(map('A1:B9', true)).toEqual(['A1:B9']);
		expect(map('D3', true)).toEqual(['D3']);
		expect(mapViewRows(createWorkbook().sheets[0], parseRange('A3')!, true)).toHaveLength(1);
	});

	it('shows every part a collaborator sends in the local order', () => {
		const peer = {
			clientId: 7,
			userName: 'Ann',
			userColor: '#123456',
			sheet: 'a-b',
			range: 'A5:B5',
			more: ['A2:B2'],
		} as RemotePresence<XlsxPresence>;
		const shown = resolveSelections([peer], () => 0, sorted());
		expect(shown.map(({ range }) => formatRange(range))).toEqual(['A2:B2', 'A3:B3']);
	});

	it('bounds and checks the parts of a payload', () => {
		const more = [...Array.from({ length: 500 }, () => 'A1'), 3, '???'];
		const clean = sanitizeXlsxPresence({ sheet: 'a-b', range: 'B2', more });
		expect(clean.more).toHaveLength(31);
		expect(sanitizeXlsxPresence({ sheet: 'a-b', range: 'B2', more: [3, '???'] })).toEqual({
			sheet: 'a-b',
			range: 'B2',
		});
	});
});
