import { describe, expect, it } from 'vitest';
import { decodeEntities, parseCssColor, parseHtmlTable } from './clipboard-html-parse';
import { applyTotalsRow } from './table-rows';
import { getCell } from '../cells';
import type { Table } from '../model';
import { styleAt } from '../styles';
import { createWorkbook, createWorksheet } from '../workbook';

// A name read from pasted HTML or from a table part is looked up in a table
// of real names; a name that is only a member of Object.prototype is an unknown name.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];

const base = styleAt(createWorkbook(), 0);
const cellOf = (style: string) =>
	parseHtmlTable(`<table><tr><td style="${style}">x</td></tr></table>`, base)?.data[0]?.[0];

describe('pasted HTML names', () => {
	for (const name of PROTOTYPE_NAMES) {
		it(`reads the colour ${name} like an unknown colour`, () => {
			expect(parseCssColor(name)).toEqual(parseCssColor('notAName'));
			expect(parseCssColor(name)).toBeUndefined();
			expect(cellOf(`color:${name}`)?.style?.font).toEqual(cellOf('color:notAName')?.style?.font);
		});

		it(`keeps the entity &${name}; as written`, () => {
			expect(decodeEntities(`a &${name}; b`)).toBe(`a &${name}; b`);
		});

		it(`reads text-align ${name} like an unknown value`, () => {
			expect(cellOf(`text-align:${name}`)?.style?.alignment).toEqual(
				cellOf('text-align:notAName')?.style?.alignment,
			);
		});

		it(`reads vertical-align ${name} like an unknown value`, () => {
			expect(cellOf(`vertical-align:${name}`)?.style?.alignment).toEqual(
				cellOf('vertical-align:notAName')?.style?.alignment,
			);
		});
	}

	it('still reads real names', () => {
		expect(parseCssColor('red')).toBeDefined();
		expect(decodeEntities('&amp;')).toBe('&');
		expect(cellOf('text-align:center')?.style?.alignment?.horizontal).toBe('center');
	});
});

const tableWith = (totalsRowFunction: string): Table => ({
	id: 1,
	name: 'T',
	displayName: 'T',
	range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
	headerRow: true,
	totalsRow: true,
	columns: [
		{ name: 'A', totalsRowLabel: 'Total' },
		{ name: 'B', totalsRowFunction },
	],
});

describe('table totals-row function names', () => {
	it('still writes a real function', () => {
		const sheet = createWorksheet('S', 1);
		applyTotalsRow(sheet, tableWith('sum'));
		expect(getCell(sheet, 3, 1)?.formula).toBe('SUBTOTAL(109,T[B])');
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`applyTotalsRow reads ${name} like an unknown function`, () => {
			const sheet = createWorksheet('S', 1);
			const other = createWorksheet('S', 1);
			applyTotalsRow(sheet, tableWith(name));
			applyTotalsRow(other, tableWith('notAFunction'));
			expect(getCell(sheet, 3, 1)?.formula).toEqual(getCell(other, 3, 1)?.formula);
			expect(getCell(sheet, 3, 1)?.formula).toBeUndefined();
		});
	}
});
