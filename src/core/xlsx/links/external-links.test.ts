import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { createWorkbook } from '../workbook';
import { getCell } from '../cells';
import { externalLinksOf } from './external-eval';
import { startupPromptOf } from './external-read';
import { collectLinkRequests, readLinkedValues } from './external-cache';
import { linksReadBy, renumberLinks } from './external-refs';
import { breakLink, changeLinkSource, setLinkValues, setStartupPrompt } from './session-api';

// Written by Excel (analysis: Workbook.ChangeLink / BreakLink): A1 =[1]Data!$A$1, B1 =LinkedName+1
// (LinkedName =[1]Data!$A$1), A2 =[1]Data!$A$2*2, A3 =[2]Data!$B$1, A4 =SUM([1]Data!$A$1:$A$2).
const fixture = () =>
	readFileSync(path.join(import.meta.dirname, '..', '__fixtures__', 'excel-external-links.xlsx'));

const text = (zip: JSZip, name: string) => zip.file(name)?.async('string');

describe('external link formulas', () => {
	it('finds and renumbers link indexes', () => {
		expect(linksReadBy("SUM([2]Data!$A$1:$A$2)+'[1]My Sheet'!B2+A1")).toEqual([2, 1]);
		expect(renumberLinks('[2]Data!$A$1+[1]Data!A2', (b) => (b > 1 ? b - 1 : undefined))).toBe(
			'[1]Data!$A$1+[1]Data!A2',
		);
		expect(renumberLinks('A1+B2', () => 9)).toBe('A1+B2');
	});
});

describe('Edit Links', () => {
	it('lists the links with their target, sheets and cached values', async () => {
		const wb = await loadXlsx(fixture());
		const links = externalLinksOf(wb);
		expect(links.map((l) => [l.kind, l.target, l.sheetNames])).toEqual([
			['workbook', 'srcA.xlsx', ['Data']],
			['workbook', 'srcC.xlsx', ['Data']],
		]);
		expect(links[0]?.sheets[0]?.cells.get('0:0')).toBe(5);
		expect(links[1]?.sheets[0]?.cells.get('0:1')).toBe('hello');
		expect(startupPromptOf(wb)).toBe('userSet');
	});

	it('evaluates external references from the cached values', async () => {
		const wb = await loadXlsx(fixture());
		const s = createEditSession(wb);
		s.calculateNow({ full: true });
		const cell = (r: number, c: number) => getCell(wb.sheets[0]!, r, c)?.value;
		expect([cell(0, 0), cell(1, 0), cell(2, 0), cell(3, 0), cell(0, 1)]).toEqual([
			5,
			14,
			'hello',
			12,
			6,
		]);
	});

	it('changes the source, rewrites the relationships and saves without the old target', async () => {
		const wb = await loadXlsx(fixture());
		const s = createEditSession(wb);
		changeLinkSource(s, 0, 'C:\\Data\\srcB.xlsx');
		expect(externalLinksOf(wb)[0]?.target).toBe('C:\\Data\\srcB.xlsx');
		const zip = await JSZip.loadAsync(await saveXlsx(wb));
		const rels = await text(zip, 'xl/externalLinks/_rels/externalLink1.xml.rels');
		expect(rels).toContain('Target="file:///C:\\Data\\srcB.xlsx"');
		expect(rels).not.toContain('srcA');
		expect(await text(zip, 'xl/externalLinks/externalLink1.xml')).not.toContain('alternateUrls');
		const again = await loadXlsx(await saveXlsx(wb));
		expect(externalLinksOf(again)[0]?.target).toBe('file:///C:\\Data\\srcB.xlsx');
		s.undo();
		expect(externalLinksOf(wb)[0]?.target).toBe('srcA.xlsx');
	});

	it('refuses an empty or unsafe source', async () => {
		const s = createEditSession(await loadXlsx(fixture()));
		expect(() => changeLinkSource(s, 0, '  ')).toThrow();
		expect(() => changeLinkSource(s, 0, 'javascript:alert(1)')).toThrow();
		expect(() => changeLinkSource(s, 5, 'a.xlsx')).toThrow();
	});

	it('breaks a link like Excel: values, #REF! names, renumbered links, part removed', async () => {
		const wb = await loadXlsx(fixture());
		const s = createEditSession(wb);
		const result = breakLink(s, 0);
		expect(result).toEqual({ formulas: 4, names: 1 });
		const sheet = wb.sheets[0]!;
		const f = (r: number, c: number) => getCell(sheet, r, c);
		expect(f(0, 0)).toMatchObject({ value: 5 });
		expect(f(0, 0)?.formula).toBeUndefined();
		expect(f(1, 0)).toMatchObject({ value: 14 });
		expect(f(3, 0)).toMatchObject({ value: 12 });
		expect(f(0, 1)).toMatchObject({ value: 6 });
		expect(f(2, 0)?.formula).toBe('[1]Data!$B$1');
		expect(wb.definedNames[0]?.formula).toBe('#REF!');
		expect(externalLinksOf(wb).map((l) => l.target)).toEqual(['srcC.xlsx']);

		const zip = await JSZip.loadAsync(await saveXlsx(wb));
		expect(Object.keys(zip.files).filter((n) => n.startsWith('xl/externalLinks/'))).toHaveLength(
			2, // externalLink2.xml and its rels
		);
		const book = (await text(zip, 'xl/workbook.xml')) ?? '';
		expect(book.match(/<externalReference /g)).toHaveLength(1);
		expect(book).toContain('#REF!');
		const again = await loadXlsx(await saveXlsx(wb));
		expect(externalLinksOf(again)).toHaveLength(1);
		expect(getCell(again.sheets[0]!, 2, 0)?.formula).toBe('[1]Data!$B$1');

		s.undo();
		expect(externalLinksOf(wb)).toHaveLength(2);
		expect(getCell(wb.sheets[0]!, 0, 0)?.formula).toBe('[1]Data!$A$1');
		expect(wb.definedNames[0]?.formula).toBe('[1]Data!$A$1');
		s.redo();
		expect(externalLinksOf(wb)).toHaveLength(1);
	});

	it('updates values from a host-supplied workbook and recalculates', async () => {
		const wb = await loadXlsx(fixture());
		const s = createEditSession(wb);
		expect(collectLinkRequests(wb, 1)).toEqual([
			{
				sheet: 'Data',
				ranges: expect.arrayContaining([
					{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
					{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
				]),
			},
		]);
		const linked = createWorkbook({ sheets: ['Data'] });
		const ls = createEditSession(linked);
		ls.setCellInput(0, 0, 0, '50');
		ls.setCellInput(0, 1, 0, '7');
		const bytes = await saveXlsx(linked);
		const cache = await readLinkedValues(wb, 0, bytes, 'srcB.xlsx');
		setLinkValues(s, 0, cache);
		const cell = (r: number, c: number) => getCell(wb.sheets[0]!, r, c)?.value;
		expect([cell(0, 0), cell(1, 0), cell(3, 0), cell(0, 1)]).toEqual([50, 14, 57, 51]);

		const zip = await JSZip.loadAsync(await saveXlsx(wb));
		const part = (await text(zip, 'xl/externalLinks/externalLink1.xml')) ?? '';
		expect(part).toContain('<v>50</v>');
		expect(part.match(/<sheetDataSet>/g)).toHaveLength(1);
		expect(part.match(/<sheetNames>/g)).toHaveLength(1);
		// The untouched link is carried byte for byte.
		expect(await text(zip, 'xl/externalLinks/externalLink2.xml')).toContain('hello');
		s.undo();
		expect(cell(0, 0)).toBe(5);
	});

	it('marks a sheet missing from the linked workbook as a refresh error', async () => {
		const wb = await loadXlsx(fixture());
		const linked = createWorkbook({ sheets: ['Other'] });
		const cache = await readLinkedValues(wb, 0, await saveXlsx(linked));
		expect(cache.sheets[0]?.refreshError).toBe(true);
		const s = createEditSession(wb);
		const before = getCell(wb.sheets[0]!, 0, 0)?.value;
		// An incomplete update is refused and the saved values are kept.
		expect(() => setLinkValues(s, 0, cache)).toThrow(
			'Some linked sheets could not be updated. The saved values were kept.',
		);
		expect(getCell(wb.sheets[0]!, 0, 0)?.value).toEqual(before);
		expect(before).not.toEqual({ error: '#REF!' });
	});

	it('saves the startup prompt as workbookPr updateLinks', async () => {
		const wb = await loadXlsx(fixture());
		const s = createEditSession(wb);
		setStartupPrompt(s, 'never');
		const zip = await JSZip.loadAsync(await saveXlsx(wb));
		expect(await text(zip, 'xl/workbook.xml')).toMatch(/<workbookPr[^>]*updateLinks="never"/);
		expect(startupPromptOf(await loadXlsx(await saveXlsx(wb)))).toBe('never');
		s.undo();
		expect(startupPromptOf(wb)).toBe('userSet');
	});
});
