import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { putCell } from '../cells';
import { loadWorkbook, saveWorkbook } from '../load';

const rels = 'xl/_rels/workbook.bin.rels';
const types = '[Content_Types].xml';
const original = 'xl/calcChain.bin';
const options = { fileName: 'linked.xlsb' };

async function relocated(target: string, path: string) {
	const bytes = readFileSync(new URL('../__fixtures__/xlsb/linked-formulas.xlsb', import.meta.url));
	const zip = await JSZip.loadAsync(bytes);
	zip.file(rels, (await zip.file(rels)!.async('string')).replace('calcChain.bin', target));
	zip.file(types, (await zip.file(types)!.async('string')).replace(original, path));
	zip.file(path, await zip.file(original)!.async('uint8array'));
	zip.remove(original);
	return zip;
}

async function edit(zip: JSZip) {
	const book = await loadWorkbook(await zip.generateAsync({ type: 'uint8array' }), options);
	putCell(book.sheets[0]!, 1, 0, { formula: 'ROUND(Feb!$B$3,2)', value: 6 });
	return saveWorkbook(book, 'xlsb');
}

it.each([
	['cache/formulas.bin', 'xl/cache/formulas.bin'],
	['../Caches/chain-1.bin', 'Caches/chain-1.bin'],
])('invalidates an exclusively owned calculation cache at %s', async (target, path) => {
	const zip = await relocated(target, path);
	const unchanged = await loadWorkbook(await zip.generateAsync({ type: 'uint8array' }), options);
	const preserved = await JSZip.loadAsync(await saveWorkbook(unchanged, 'xlsb'));
	expect(await preserved.file(path)!.async('uint8array')).toEqual(
		await zip.file(path)!.async('uint8array'),
	);
	const bytes = await edit(zip);
	const output = await JSZip.loadAsync(bytes);
	expect(output.file(path)).toBeNull();
	expect(await output.file(rels)!.async('string')).not.toContain('calcChain');
	expect(await output.file(types)!.async('string')).not.toContain(path);
	const book = await loadWorkbook(bytes, options);
	expect(book.sheets[0]!.rows.get(1)?.get(0)).toMatchObject({
		formula: 'ROUND(Feb!$B$3,2)',
		value: 6,
	});
});

it.each(['other records', 'shared part', 'outgoing links', 'other type'] as const)(
	'keeps a nonstandard part with %s out of cache removal',
	async (problem) => {
		const path = 'xl/cache/formulas.bin';
		const target = 'cache/formulas.bin';
		const zip = await relocated(target, path);
		if (problem === 'other records')
			zip.file(path, await zip.file('xl/workbook.bin')!.async('uint8array'));
		if (problem === 'shared part')
			zip.file(
				rels,
				(await zip.file(rels)!.async('string')).replace(
					'</Relationships>',
					`<Relationship Id="also" Type="urn:custom" Target="${target}"/></Relationships>`,
				),
			);
		if (problem === 'outgoing links')
			zip.file(
				'xl/cache/_rels/formulas.bin.rels',
				'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
			);
		if (problem === 'other type')
			zip.file(
				types,
				(await zip.file(types)!.async('string')).replace(
					'application/vnd.ms-excel.calcChain',
					'application/octet-stream',
				),
			);
		await expect(edit(zip)).rejects.toThrow(/cannot|referenced/i);
	},
);
