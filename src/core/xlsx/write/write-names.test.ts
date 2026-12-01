import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { putCell } from '../cells';
import type { Table } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { PackageWriter } from './package-writer';
import { saveXlsx } from './save';
import { totalsRowFormulas } from './tables';

// A content type, a part extension or a totals-row function read from the
// file is looked up in a table of real names; a name that is only a member of Object.prototype is
// an unknown name.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];

const textOf = async (bytes: Uint8Array, name: string): Promise<string> =>
	(await (await JSZip.loadAsync(bytes)).file(name)?.async('string')) ?? '';

describe('part extensions in [Content_Types].xml', () => {
	for (const name of PROTOTYPE_NAMES) {
		it(`gives a part ending in .${name} the generic content type`, async () => {
			const writer = new PackageWriter(undefined);
			writer.add('xl/workbook.xml', '<workbook/>');
			writer.add(`xl/embeddings/x.${name}`, new Uint8Array([1]));
			const types = await textOf(await writer.build(), '[Content_Types].xml');
			expect(types).toContain(
				`PartName="/xl/embeddings/x.${name}" ContentType="application/octet-stream"`,
			);
			expect(types).not.toMatch(/function|\[object/);
		});
	}
});

describe('sheet part content types', () => {
	for (const name of PROTOTYPE_NAMES) {
		it(`writes a sheet whose source part says ContentType="${name}" like any worksheet`, async () => {
			const wb = createWorkbook();
			putCell(wb.sheets[0]!, 0, 0, { value: 1 });
			const zip = await JSZip.loadAsync(await saveXlsx(wb));
			const types = await zip.file('[Content_Types].xml')!.async('string');
			zip.file(
				'[Content_Types].xml',
				types.replace(
					/(PartName="\/xl\/worksheets\/sheet1\.xml" ContentType=")[^"]*"/,
					`$1${name}"`,
				),
			);
			const loaded = await loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
			const saved = await saveXlsx(loaded);
			const rels = await textOf(saved, 'xl/_rels/workbook.xml.rels');
			expect(rels).toContain('relationships/worksheet"');
			expect(rels).not.toMatch(/function|\[object/);
		});
	}
});

const tableWith = (totalsRowFunction: string): Table => ({
	id: 1,
	name: 'T',
	displayName: 'T',
	range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
	headerRow: true,
	totalsRow: true,
	columns: [{ name: 'A' }, { name: 'B', totalsRowFunction }],
});

describe('saved totals-row formulas', () => {
	it('still writes a real function', () => {
		const sheet = createWorkbook().sheets[0]!;
		expect(totalsRowFormulas(sheet, tableWith('sum'), ['A', 'B']).get('3:1')).toBe(
			'SUBTOTAL(109,T[B])',
		);
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`reads totalsRowFunction ${name} like an unknown function`, () => {
			const sheet = createWorkbook().sheets[0]!;
			expect(totalsRowFormulas(sheet, tableWith(name), ['A', 'B']).size).toBe(0);
		});
	}
});
