// Merges of files as a whole: those that Excel saved, parts that nothing here reads, more overlaps
// than anyone would go through, and what still needs a decision about the file.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { OTHER_PROJECT, SYNTHETIC_PROJECT } from '../../opc/__fixtures__/vba-packages';
import { mapStrictPackageParts } from '../../opc/strict-markup';
import type { MergeOverlap, MergeSide } from '../../text/merge-overlap';
import { getCell, putCell } from '../cells';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/load';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/save';
import { differences, fixtureFile } from './merge-cases-fixtures';
import { mergeWorkbookSnapshots } from './merge-snapshots';

const edited = async (bytes: Uint8Array, ...edits: ((book: Workbook) => void)[]) => {
	const book = await loadXlsx(bytes);
	for (const edit of edits) edit(book);
	return saveXlsx(book);
};
const zipped = async (bytes: Uint8Array, edit: (zip: JSZip) => unknown) => {
	const zip = await JSZip.loadAsync(bytes);
	await edit(zip);
	return zip.generateAsync({ type: 'uint8array' });
};
const type =
	(row: number, value: string, sheet = 0) =>
	(book: Workbook) => {
		const target = book.sheets.filter(({ carriedSheet }) => !carriedSheet)[sheet]!;
		putCell(target, row, 40, { value });
	};
type Files = readonly [Uint8Array, Uint8Array, Uint8Array];
async function offered(files: Files): Promise<readonly MergeOverlap[]> {
	const result = await mergeWorkbookSnapshots(...files);
	if (result.status !== 'unresolved' || !result.overlaps) throw new Error(JSON.stringify(result));
	return result.overlaps;
}
async function take(files: Files, side: MergeSide) {
	const overlaps = await offered(files);
	const choices = Object.fromEntries(overlaps.map(({ id }) => [id, side]));
	const result = await mergeWorkbookSnapshots(...files, { choices });
	if (result.status !== 'merged') throw new Error(JSON.stringify(result));
	return result.bytes;
}

describe('files that Excel or openpyxl saved', () => {
	it.each([
		'excel-features',
		'excel-shapes',
		'excel-smartart',
		'excel-sparklines',
		'excel-custom-views',
		'excel-external-links',
		'excel-slicer-timeline',
		'excel-pivot-slicer-both',
		'excel-threaded-comments',
		'excel-connection-text-query',
		'excel-control-chars',
		'openpyxl-features',
	])('%s: edits of different cells combine and keep everything else', async (name) => {
		const base = fixtureFile(`${name}.xlsx`);
		const [mine, theirs] = [type(300, 'mine'), type(302, 'theirs')];
		const result = await mergeWorkbookSnapshots(
			base,
			await edited(base, mine),
			await edited(base, theirs),
		);
		if (result.status !== 'merged') throw new Error(JSON.stringify(result));
		expect(await differences(result.bytes, await edited(base, mine, theirs))).toEqual([]);
	});
});

describe('a file in the Strict format', () => {
	it('stays one, with the edits of both versions', async () => {
		const base = await zipped(fixtureFile('excel-features.xlsx'), (zip) =>
			mapStrictPackageParts(zip, 'xl/workbook.xml', 'write'),
		);
		const [mine, theirs] = [type(300, 'mine'), type(302, 'theirs')];
		const result = await mergeWorkbookSnapshots(
			base,
			await edited(base, mine),
			await edited(base, theirs),
		);
		if (result.status !== 'merged') throw new Error(JSON.stringify(result));
		const zip = await JSZip.loadAsync(result.bytes);
		expect(await zip.file('xl/workbook.xml')!.async('string')).toContain('purl.oclc.org');
		expect(await differences(result.bytes, await edited(base, mine, theirs))).toEqual([]);
	});
});

describe('parts that nothing here reads', () => {
	const LINK = '<Relationship Id="opaque" Type="urn:test" Target="custom/data.xml"/>';
	const RELS: Record<string, string> = {
		root: '_rels/.rels',
		workbook: 'xl/_rels/workbook.xml.rels',
	};
	const withPart = (bytes: Uint8Array, owner: string, text: string) =>
		zipped(bytes, async (zip) => {
			const rels = await zip.file(RELS[owner]!)!.async('string');
			zip.file(RELS[owner]!, rels.replace('</Relationships>', `${LINK}</Relationships>`));
			zip.file(owner === 'root' ? 'custom/data.xml' : 'xl/custom/data.xml', `<data>${text}</data>`);
		});
	it.each(['root', 'workbook'])('of the %s are taken from one version', async (owner) => {
		const start = await saveXlsx(createWorkbook());
		const files: Files = [
			await withPart(start, owner, 'base'),
			await withPart(await edited(start, type(1, 'mine')), owner, 'mine'),
			await withPart(await edited(start, type(2, 'theirs')), owner, 'theirs'),
		];
		expect((await offered(files)).map(({ place }) => place.at(-1)!.kind)).toEqual([
			owner === 'root' ? 'settings' : 'data',
		]);
		for (const side of ['mine', 'theirs'] as const) {
			const bytes = await take(files, side);
			const zip = await JSZip.loadAsync(bytes);
			const part = Object.keys(zip.files).find((name) => name.endsWith('custom/data.xml'))!;
			expect(await zip.file(part)!.async('string')).toBe(`<data>${side}</data>`);
			const [sheet] = (await loadXlsx(bytes)).sheets;
			expect([1, 2].map((row) => getCell(sheet!, row, 40)?.value)).toEqual(['mine', 'theirs']);
		}
	});
});

describe('the size of the choices', () => {
	it('grows to a sheet for scattered cells that would be too many', async () => {
		const fill = (text: string) => (book: Workbook) => {
			for (let at = 0; at < 600; at++)
				putCell(book.sheets[0]!, at * 3, (at % 2) * 9, { value: `${text}${at}` });
		};
		const base = await edited(await saveXlsx(createWorkbook()), fill('base'));
		const files: Files = [
			base,
			await edited(base, fill('mine')),
			await edited(base, fill('theirs')),
		];
		expect(await offered(files)).toMatchObject([{ place: [{ kind: 'cells' }] }]);
		expect(getCell((await loadXlsx(await take(files, 'theirs'))).sheets[0]!, 1797, 9)?.value).toBe(
			'theirs599',
		);
	});

	it('ignores a choice for other content', async () => {
		const base = await edited(await saveXlsx(createWorkbook()), type(1, 'base'));
		const mine = await edited(base, type(1, 'mine'));
		const [first] = await offered([base, mine, await edited(base, type(1, 'theirs'))]);
		const later = await edited(base, type(1, 'theirs, again'));
		const result = await mergeWorkbookSnapshots(base, mine, later, {
			choices: { [first!.id]: 'mine' },
		});
		expect(result.status).toBe('unresolved');
	});
});

describe('both versions added something under one name', () => {
	it('keeps both sheets, and formulas go on naming their own', async () => {
		const base = await saveXlsx(createWorkbook());
		const add = (value: number) => (book: Workbook) => {
			book.sheets.push({ ...createWorkbook().sheets[0]!, name: 'Added', sheetId: 2 });
			putCell(book.sheets[1]!, 0, 0, { value });
			putCell(book.sheets[0]!, value, 0, { value, formula: 'Added!A1' });
		};
		const result = await mergeWorkbookSnapshots(
			base,
			await edited(base, add(1)),
			await edited(base, add(2)),
		);
		if (result.status !== 'merged') throw new Error(JSON.stringify(result));
		const book = await loadXlsx(result.bytes);
		const valueOf = (formula: string | undefined) => {
			const name = formula!.split('!')[0]!.replace(/'/gu, '');
			return getCell(
				book.sheets.find((sheet) => sheet.name === name)!,
				0,
				0,
			)?.value;
		};
		expect(book.sheets).toHaveLength(3);
		for (const value of [1, 2])
			expect(valueOf(getCell(book.sheets[0]!, value, 0)?.formula)).toBe(value);
	});
});

describe('names of things that JavaScript objects have', () => {
	it.each(['constructor', '__proto__', 'toString'])('%s is a name like any other', async (name) => {
		const base = await edited(await saveXlsx(createWorkbook({ sheets: ['Sheet1', name] })));
		const define = (formula: string) => (book: Workbook) =>
			book.definedNames.push({ name, formula });
		const files: Files = [
			base,
			await edited(base, define('Sheet1!$A$1'), type(1, 'mine', 1)),
			await edited(base, define('Sheet1!$A$2'), type(1, 'theirs', 1)),
		];
		expect((await offered(files)).map(({ place }) => place.at(-1)!.kind)).toEqual([
			'cell',
			'definedName',
		]);
		const book = await loadXlsx(await take(files, 'mine'));
		expect(book.definedNames).toMatchObject([{ name, formula: 'Sheet1!$A$1' }]);
	});
});

describe('macros that both versions changed', () => {
	it('are still a decision about the whole file', async () => {
		const macros = (vbaProject: Uint8Array) => async (bytes: Uint8Array) =>
			zipped(bytes, (zip) => zip.file('xl/vbaProject.bin', vbaProject));
		const base = await saveXlsx(createWorkbook(), { vbaProject: SYNTHETIC_PROJECT });
		const other = OTHER_PROJECT.slice();
		other[other.length - 1]! ^= 1;
		const result = await mergeWorkbookSnapshots(
			base,
			await macros(OTHER_PROJECT)(base),
			await macros(other)(base),
		);
		expect(result).toEqual({
			status: 'unresolved',
			issues: ['Unmapped package part changed concurrently: xl/vbaProject.bin.'],
		});
	});
});
