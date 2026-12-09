import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx } from './edit';
import { analyzeVisioFormula, evaluateVisioFormula } from './formula';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, shape } from './test-fixtures';

const pageName = 'visio/pages/page1.xml';
const removeNeighbor = { type: 'delete-shape' as const, pageId: '0', shapeId: '1' };
const separatorCell = (value: string, formula: string) =>
	`<Cell N="Value" V="${value}" U="STR" F="${formula}"/>`;
const nativeStyleSheet = (cachedCells: string[]) =>
	fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', cell('Width', 4) + cell('Height', 2) + rectangle)}${shape(
					'2',
					cell('Width', 4) +
						cell('Height', 2) +
						rectangle +
						`<Section N="User">${cachedCells
							.map((source, index) => `<Row N="Separator${index}">${source}</Row>`)
							.join('')}</Section>`,
				)}</Shapes>`,
			},
		],
	});

describe('preserving Visio locale-dependent separator formulas', () => {
	it.each(['DECIMALSEP', 'LISTSEP'])('%s has no implicit cell reference', (name) => {
		const formula = `${name}()`;
		expect(analyzeVisioFormula(formula)).toMatchObject({
			dynamic: false,
			opaque: false,
			references: [],
			unsupportedFunctions: [name],
		});
		expect(() => evaluateVisioFormula(formula, () => ({ value: 0, unit: 'scalar' }))).toThrow(
			/Unsupported function/,
		);
		expect(analyzeVisioFormula(`${name}(1)`)).toMatchObject({ dynamic: true, opaque: true });
	});

	it('keeps both saved separators and all other package parts on unrelated shape deletion', async () => {
		const entries = [separatorCell(',', 'DECIMALSEP()'), separatorCell(';', 'LISTSEP()')];
		const beforeBytes = await nativeStyleSheet(entries);
		const saved = await editVsdx(beforeBytes, [removeNeighbor]);
		expect(saved.changedParts).toEqual([pageName]);
		expect(saved.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		expect((await parseVsdx(saved.bytes)).pages[0]!.shapes.map((item) => item.id)).toEqual(['2']);
		const before = await JSZip.loadAsync(beforeBytes, { checkCRC32: true });
		const after = await JSZip.loadAsync(saved.bytes, { checkCRC32: true });
		const page = await after.file(pageName)!.async('string');
		for (const entry of entries) expect(page).toContain(entry);
		for (const [path, entry] of Object.entries(before.files))
			if (!entry.dir && path !== pageName)
				expect(await after.file(path)!.async('uint8array')).toEqual(
					await entry.async('uint8array'),
				);
	});

	it('does not ignore a real sheet reference elsewhere in a separator formula', async () => {
		const original = await nativeStyleSheet([
			separatorCell(',', 'GUARD(IF(Sheet.1!Width&gt;1IN,DECIMALSEP(),LISTSEP()))'),
		]);
		const unchanged = original.slice();
		await expect(editVsdx(original, [removeNeighbor])).rejects.toMatchObject({
			code: 'EDIT_REFERENCED_DELETE',
		});
		expect(original).toEqual(unchanged);
	});
});
