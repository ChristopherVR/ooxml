import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { nameRange, queryNames } from '../links/query-targets';
import type { DefinedName } from '../model';
import { loadXlsx } from '../read';
import { createWorkbook } from '../workbook';
import { saveXlsx } from './index';
import { HEAD, miniPackage, R, ws, X } from './mini-package-fixtures';

const local = (name: string, formula = 'Data!$A$1:$B$2'): DefinedName => ({
	name,
	formula,
	localSheet: 0,
});
const found = (query: string, ...names: DefinedName[]) => {
	const workbook = createWorkbook({ sheets: ['Data', 'Other'] });
	workbook.definedNames = names;
	return queryNames(workbook)(0, query)?.name;
};

/** A query that fills cells of Data, which no table holds. */
async function rangeQuery(query: string, ...names: DefinedName[]) {
	const workbook = await loadXlsx(
		await miniPackage({
			sheets: [
				{
					name: 'Data',
					xml: ws('<row r="1"><c r="A1"><v>1</v></c></row>'),
					rels: `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/queryTable" Target="../queryTables/queryTable1.xml"/></Relationships>`,
				},
			],
			parts: {
				'xl/queryTables/queryTable1.xml': `${HEAD}<queryTable xmlns="${X}" name="${query}" connectionId="1"/>`,
			},
			contentTypes:
				'<Override PartName="/xl/queryTables/queryTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"/>',
		}),
	);
	workbook.definedNames = names;
	const zip = await JSZip.loadAsync(await saveXlsx(workbook));
	return /name="([^"]*)" connectionId/.exec(
		(await zip.file('xl/queryTables/queryTable1.xml')?.async('string')) ?? '',
	)?.[1];
}

// Excel 16.0 build 20625 saved these pairs of `queryTable/@name` and defined name.
const PAIRS = [
	['A1', 'A1_'],
	['my data-1', 'my_data_1'],
	['2024 (x)', '_2024__x'],
	['R1C1', '_R1C1'],
	['C', 'C_'],
	['XFD1', 'XFD1_'],
	["a&b's", 'a_b_s'],
	['été', 'été'],
	['a?b\\c', 'a?b\\c'],
] as const;

describe('the defined name of a query whose own name a defined name may not have', () => {
	it.each(PAIRS)('takes %s for %s', (query, name) => {
		expect(found(query, local('Unrelated'), local(name))).toBe(name);
	});

	it('prefers the exact name, the sheet itself, and no name that is there twice', () => {
		expect(found('a_1', local('a__1'), local('a_1'))).toBe('a_1');
		expect(found('Q', { ...local('Q'), localSheet: 1 })).toBeUndefined();
		expect(found('Q', { name: 'Q', formula: 'Data!$A$1' }, local('q'))).toBe('q');
		expect(found('Q', local('Q'), local('q'))).toBeUndefined();
	});

	it('keeps the query on save, and drops it once its cells are gone', async () => {
		expect(await rangeQuery('my data-1', local('my_data_1'))).toBe('my data-1');
		expect(await rangeQuery('my data-1', local('my_data_1', 'Data!#REF!'))).toBeUndefined();
		expect(await rangeQuery('my data-1', local('other'))).toBeUndefined();
	});
});

it('reads only a plain range of the same sheet as the cells of a query', () => {
	expect(nameRange(local('q', "'O''Brien'!$B$2"), "o'brien")?.start).toEqual({ row: 1, col: 1 });
	expect(nameRange(local('q', 'Other!$B$2'), 'Data')).toBeUndefined();
	expect(nameRange(local('q', '5'), 'Data')).toBeUndefined();
	expect(nameRange(undefined, 'Data')).toBeUndefined();
});
