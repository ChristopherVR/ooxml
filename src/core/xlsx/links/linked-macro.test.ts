import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import { keptMacroOf } from '../edit/kept-macro';
import { createWorkbook, linkedMacroOf, loadXlsx } from '../index';
import type { Workbook } from '../model';
import type { ExternalLink } from '../model-links';
import { externalLinksOf } from './external-eval';

const link = (target: string, kind: ExternalLink['kind'] = 'workbook'): ExternalLink => ({
	part: `xl/externalLinks/${target.length}.xml`,
	kind,
	target,
	sheetNames: [],
	sheets: [],
});

function find(assignment: string, links: ExternalLink[], format: Workbook['format'] = 'xlsm') {
	const workbook = { ...createWorkbook(), format, externalLinks: links };
	const found = linkedMacroOf(workbook, keptMacroOf(assignment)!);
	return found && [found.index, found.file, found.procedure, found.target];
}

describe('linkedMacroOf', () => {
	it('reads the link number of an assignment as Excel saves it', () => {
		const links = [link('Rates.xlsx'), link('file:///C:\\Team\\Other%20book.xlsm')];
		expect(find('[2]!Module1.Run', links)).toEqual([
			1,
			'Other book.xlsm',
			'Module1.Run',
			'file:///C:\\Team\\Other%20book.xlsm',
		]);
		for (const format of ['xlsx', 'xltx', 'xltm', 'xlam'] as const)
			expect(find('[1]!Run', links, format)?.[0]).toBe(0);
	});

	it.each([
		['https://files.example.test/a/Tools.xlsm?web=1#x', 'Tools.xlsm'],
		['\\\\server\\share\\Tools.xlsm', 'Tools.xlsm'],
		['../shared/100%.xlsm', '100%.xlsm'],
		['Tools #2.xlsm', 'Tools #2.xlsm'],
	])('names the file of %s', (target, file) => {
		expect(find('[1]!Run', [link(target)])?.[1]).toBe(file);
	});

	it('finds a book named in the assignment when exactly one link has that file name', () => {
		const links = [link('Rates.xlsx'), link("file:///C:\\Team\\Ann's%20book.XLSM")];
		expect(find("'Ann''s book.xlsm'!Run", links)?.slice(0, 3)).toEqual([
			1,
			"Ann's book.XLSM",
			'Run',
		]);
		expect(find('Rates.xlsx!Run', links)?.[0]).toBe(0);
		expect(find("'Missing.xlsm'!Run", links)).toBeUndefined();
		expect(find('Rates.xlsx!Run', [...links, link('D:\\Old\\rates.XLSX')])).toBeUndefined();
		expect(find("'D:\\Old\\Rates.xlsx'!Run", links)).toBeUndefined();
		expect(find("'[Rates.xlsx]Sheet1'!Run", links)).toBeUndefined();
	});

	it('stays inert for expressions, other links and numbers with no link', () => {
		const links = [link('Rates.xlsx'), link('Quotes', 'dde'), link('Object.doc', 'ole')];
		for (const text of ['[1]!Run(2)', '[1]!Run "a"', '[0]!Run(1)', '[1]!'])
			expect(find(text, links)).toBeUndefined();
		for (const text of ['[2]!Run', '[3]!Run', '[4]!Run', '[999999]!Run'])
			expect(find(text, links)).toBeUndefined();
	});

	it('does not guess what a link number means in a binary, OpenDocument or new workbook', () => {
		for (const format of ['xlsb', 'xls', 'ods', 'csv', 'new'] as const)
			expect(find('[1]!Run', [link('Rates.xlsx')], format)).toBeUndefined();
	});

	it('refuses a target that Edit Links refuses or that could mislead the user', () => {
		for (const target of [
			'',
			'   ',
			'folder/',
			'javascript:void(0)//Tools.xlsm',
			'a'.repeat(3000) + '.xlsm',
			'Tools\nTrusted.xlsm',
			'Tools\u202emslx.exe',
			'Tools%E2%80%AEmslx.exe',
			'Tools\u200b.xlsm',
			'Trusted.xlsm%2F..%2FTools.xlsm',
			'Tools%0ATrusted.xlsm',
			// Characters that show nothing: a soft hyphen, a Hangul filler, a selector, a tag, a blank.
			'Tools\u00ad.xlsm',
			'Tools\u3164.xlsm',
			'Tools\ufe0e.xlsm',
			'Tools%F3%A0%81%81.xlsm',
			'Tools\u2800.xlsm',
			// Longer than any file name, so the text after it could be out of sight.
			'a'.repeat(300) + '.xlsm',
		])
			expect(find('[1]!Run', [link(target)])).toBeUndefined();
	});

	it('refuses a procedure whose name shows nothing', () => {
		const links = [link('Tools.xlsm')];
		expect(find('[1]!\u3164', links)).toBeUndefined();
		expect(find('[1]!Run\uffa0', links)).toBeUndefined();
		expect(find('Tools.xlsm!Module1.\u115f', links)).toBeUndefined();
	});

	it('reads the links of a workbook saved by Excel', async () => {
		const bytes = readFileSync(resolve('xlsx/__fixtures__/excel-external-links.xlsx'));
		const workbook = await loadXlsx(new Uint8Array(bytes));
		const found = linkedMacroOf(workbook, keptMacroOf('[1]!Run')!);
		expect(found?.file).toBe('srcA.xlsx');
		expect(found?.link).toBe(externalLinksOf(workbook)[0]);
	});
});
