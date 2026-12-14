import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { DocumentModel, Table } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS, docx, p } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

const tbl = (tblPr: string, grid: string, rows: string) =>
	`<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid>${grid}</w:tblGrid>${rows}</w:tbl>` + p('After');
const row = (cells: string[], tcPr = '', trPr = '') =>
	`<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cells
		.map((cell) => `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ''}${p(cell)}</w:tc>`)
		.join('')}</w:tr>`;
const grid = (...widths: number[]) => widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('');
const plainRows = row(['A1', 'B1']) + row(['A2', 'B2']);

/** Saved and reloaded after accepting or rejecting every change. */
async function resolved(bytes: Uint8Array, mode: 'accept' | 'reject'): Promise<DocumentModel> {
	const loaded = await loadDocx(bytes);
	const model =
		mode === 'accept' ? acceptAllRevisions(loaded.model) : rejectAllRevisions(loaded.model);
	const reloaded = (await loadDocx(await loaded.save(model))).model;
	expect(listRevisions(reloaded)).toEqual([]);
	return reloaded;
}

async function compareBoth(original: string, revised: string) {
	const result = await compareDocuments(await docx(original), await docx(revised), COMPARE_OPTIONS);
	expect(result.notCompared).not.toContain('tableFormatting');
	return {
		result,
		accepted: await resolved(result.bytes, 'accept'),
		rejected: await resolved(result.bytes, 'reject'),
	};
}

const firstTable = (model: DocumentModel) =>
	model.blocks.find((block): block is Table => block.type === 'table')!;

describe('compareDocuments table properties', () => {
	it.each([0, 1, 3])(
		'tracks only the cells of a column added or removed at index %i',
		async (index) => {
			const supplies = [
				['Item', 'Quantity', 'Price'],
				['Paper', '10', '4.00'],
				['Pens', '25', '1.20'],
				['Folders', '8', '2.50'],
				['Staples', '3', '0.90'],
			];
			const discount = ['Discount', '0%', '5%', '0%', '10%'];
			const wider = supplies.map((cells, i) => [
				...cells.slice(0, index),
				discount[i]!,
				...cells.slice(index),
			]);
			const table = (rows: string[][], width: number) =>
				tbl(
					'',
					grid(...rows[0]!.map(() => width)),
					rows.map((cells) => row(cells, `<w:tcW w:w="${width}" w:type="dxa"/>`)).join(''),
				);
			const narrow = table(supplies, 3000);
			const wide = table(wider, 2250);
			const check = (model: DocumentModel, rows: string[][], width: number) => {
				expect(model.blocks.filter((block) => block.type === 'table')).toHaveLength(1);
				const saved = firstTable(model);
				expect(saved.grid).toEqual(rows[0]!.map(() => width));
				expect(saved.rows.map((cells) => cells.map((cell) => cell.widthTwips))).toEqual(
					rows.map((cells) => cells.map(() => width)),
				);
				expect(
					saved.rows.map((cells) =>
						cells.map((cell) => cell.paragraphs[0]!.runs.map((run) => run.text).join('')),
					),
				).toEqual(rows);
			};
			for (const insert of [true, false]) {
				const { result, accepted, rejected } = insert
					? await compareBoth(narrow, wide)
					: await compareBoth(wide, narrow);
				expect(result.summary).toMatchObject({
					insertions: insert ? 5 : 0,
					deletions: insert ? 0 : 5,
				});
				expect(result.model.blocks.filter((block) => block.type === 'table')).toHaveLength(1);
				const compared = firstTable(result.model);
				expect(compared.gridRevision).toBeDefined();
				const revisions = listRevisions(result.model);
				expect(revisions.filter((entry) => entry.row)).toHaveLength(0);
				expect(revisions.filter((entry) => entry.cell)).toHaveLength(5);
				expect(new Set(revisions.map((entry) => entry.id)).size).toBe(6);
				for (const cells of compared.rows) {
					expect(cells[index]!.cellRevision).toMatchObject({
						...COMPARE_OPTIONS,
						kind: insert ? 'cellInsert' : 'cellDelete',
						id: expect.stringMatching(/^\d+$/),
					});
				}
				check(insert ? accepted : rejected, wider, 2250);
				check(insert ? rejected : accepted, supplies, 3000);
			}
		},
	);

	it('records a changed grid as w:tblGridChange', async () => {
		const { result, accepted, rejected } = await compareBoth(
			tbl('', grid(2000, 2000), plainRows),
			tbl('', grid(3000, 1000), plainRows),
		);
		const xml = await (
			await JSZip.loadAsync(result.bytes)
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml).toContain('<w:tblGridChange');
		expect(firstTable(accepted).grid).toEqual([3000, 1000]);
		expect(firstTable(rejected).grid).toEqual([2000, 2000]);
	});

	it('restores a table style only the original defines, copying its definition', async () => {
		const styled = async (style: string) => {
			const zip = await JSZip.loadAsync(
				await docx(tbl(style ? `<w:tblStyle w:val="${style}"/>` : '', grid(2000, 2000), plainRows)),
			);
			if (style)
				zip.file(
					'word/styles.xml',
					`<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="table" w:styleId="${style}"><w:name w:val="${style}"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr></w:style></w:styles>`,
				);
			return zip.generateAsync({ type: 'uint8array' });
		};
		const result = await compareDocuments(
			await styled('OldGrid'),
			await styled(''),
			COMPARE_OPTIONS,
		);
		expect(result.notCompared).not.toContain('tableFormatting');
		expect(result.model.tableStyles?.styles.OldGrid).toBeDefined();
		expect(firstTable(await resolved(result.bytes, 'reject')).style).toBe('OldGrid');
		expect(firstTable(await resolved(result.bytes, 'accept')).style).toBeUndefined();
	});

	it('restores a floating table position', async () => {
		const floating =
			'<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:tblpY="1"/>';
		const { accepted, rejected } = await compareBoth(
			tbl(floating, grid(2000, 2000), plainRows),
			tbl('', grid(2000, 2000), plainRows),
		);
		expect(firstTable(accepted).floating).toBeUndefined();
		expect(firstTable(rejected).floating).toMatchObject({
			verticalAnchor: 'text',
			yTwips: 1,
			leftFromTextTwips: 180,
		});
	});

	it.each(['noWrap', 'hideMark'] as const)('restores the cell flag %s', async (flag) => {
		const { accepted, rejected } = await compareBoth(
			tbl('', grid(2000, 2000), row(['A1', 'B1'], `<w:${flag}/>`) + row(['A2', 'B2'])),
			tbl('', grid(2000, 2000), plainRows),
		);
		expect(firstTable(accepted).rows[0]![0]![flag]).toBeFalsy();
		expect(firstTable(rejected).rows[0]![0]![flag]).toBe(true);
	});

	const written = (model: DocumentModel) => {
		const table = firstTable(model);
		return {
			table: table.writtenProperties,
			row: table.rowProperties?.[0]?.writtenProperties,
			cell: table.rows[0]![0]!.writtenProperties,
		};
	};
	it.each([
		['table shading', '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>', '', ''],
		[
			'caption and description',
			'<w:tblCaption w:val="Prices"/><w:tblDescription w:val="List"/>',
			'',
			'',
		],
		['table cell spacing', '<w:tblCellSpacing w:w="60" w:type="dxa"/>', '', ''],
		['row alignment', '', '<w:jc w:val="center"/>', ''],
		['row cell spacing', '', '<w:tblCellSpacing w:w="40" w:type="dxa"/>', ''],
		['a hidden row', '', '<w:hidden/>', ''],
		['a fit-text cell', '', '', '<w:tcFitText/>'],
	])('tracks and restores %s', async (_name, tblPr, trPr, tcPr) => {
		const table = tbl(tblPr, grid(2000, 2000), row(['A1', 'B1'], tcPr, trPr) + row(['A2', 'B2']));
		const plain = tbl('', grid(2000, 2000), plainRows);
		const changed = (await loadDocx(await docx(table))).model;
		expect(Object.values(written(changed)).some(Boolean)).toBe(true);
		for (const [original, revised] of [
			[plain, table],
			[table, plain],
		] as const) {
			const { result, accepted, rejected } = await compareBoth(original, revised);
			expect(listRevisions(result.model).map((entry) => entry.kind)).toEqual(['tableChange']);
			expect(written(accepted)).toEqual(written((await loadDocx(await docx(revised))).model));
			expect(written(rejected)).toEqual(written((await loadDocx(await docx(original))).model));
		}
	});

	it('shows a row merged differently as deleted and inserted', async () => {
		const { accepted, rejected } = await compareBoth(
			tbl(
				'',
				grid(2000, 2000),
				row(['A1', 'B1'], '<w:vMerge w:val="restart"/>') +
					`<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr>${p('')}</w:tc><w:tc>${p('B2')}</w:tc></w:tr>`,
			),
			tbl('', grid(2000, 2000), row(['A1', 'B1']) + row(['', 'B2'])),
		);
		expect(firstTable(accepted).rows[0]![0]!.verticalMerge).toBeUndefined();
		expect(firstTable(rejected).rows.map((cells) => cells[0]!.verticalMerge)).toEqual([
			'restart',
			'continue',
		]);
	});

	it('restores a table with merged cells that was replaced whole', async () => {
		const { accepted, rejected } = await compareBoth(
			tbl(
				'',
				grid(2000, 2000),
				`<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>${p('A1')}</w:tc></w:tr>` +
					row(['A2', 'B2']),
			),
			tbl('', grid(2000, 2000), row(['A1', '']) + row(['A2', 'B2'])),
		);
		expect(firstTable(accepted).rows[0]).toHaveLength(2);
		expect(firstTable(rejected).rows[0]).toHaveLength(1);
		expect(firstTable(rejected).rows[0]![0]!.gridSpan).toBe(2);
	});
});
