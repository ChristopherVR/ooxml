// The macros and the custom ribbon are chosen as one unit, in the same list as every other overlap,
// and stay with the sheets that the project has modules for.
import { describe, expect, it } from 'vitest';
import { mergeMacros } from '../../opc/merge-macros';
import { macroSnapshot } from '../../opc/vba-merge';
import type { MergeSide } from '../../text/merge-overlap';
import { getCell } from '../cells';
import { requiresMacroCopy } from '../document-modules';
import { loadXlsx } from '../read/load';
import { detachedFiles, MACRO_CASES, macroFiles, staleFiles } from './merge-macros-fixtures';
import { mergeWorkbookSnapshots } from './merge-snapshots';

const caseNamed = (name: string) => macroFiles(MACRO_CASES.find((item) => item.name === name)!);

async function offered(files: Awaited<ReturnType<typeof macroFiles>>) {
	const result = await mergeWorkbookSnapshots(...files);
	if (result.status !== 'unresolved' || !result.overlaps) throw new Error(JSON.stringify(result));
	return result.overlaps;
}

describe('macros and a custom ribbon that need a decision', () => {
	it.each(MACRO_CASES.map((item) => [item.name, item] as const))('%s', async (_name, item) => {
		const files = await macroFiles(item);
		const overlaps = await offered(files);
		expect(overlaps.map(({ place }) => place.map(({ kind }) => kind))).toEqual(item.places);
		for (const [at, side] of (['mine', 'theirs'] satisfies MergeSide[]).entries()) {
			const result = await mergeWorkbookSnapshots(...files, {
				choices: Object.fromEntries(overlaps.map(({ id }) => [id, side])),
			});
			if (result.status !== 'merged') throw new Error(JSON.stringify(result));
			const chosen = await macroSnapshot(files[at + 1]!);
			const merged = await macroSnapshot(result.bytes);
			expect(merged.content, side).toBe(chosen.content);
			expect(merged.signed).toBe(chosen.signed);
			const book = await loadXlsx(result.bytes);
			const version = await loadXlsx(files[at + 1]!);
			expect(book.vba?.trusted).toBe(version.vba?.trusted);
			expect(requiresMacroCopy(book)).toBe(false);
			expect(book.sheets.map(({ name, codeName }) => [name, codeName])).toEqual(
				version.sheets.map(({ name, codeName }) => [name, codeName]),
			);
			expect(getCell(book.sheets[0]!, 60, 0)?.value).toBe('only mine');
			expect(getCell(book.sheets[0]!, 62, 0)?.value).toBe('only theirs');
		}
	});

	it('can come from another version than the cells', async () => {
		const files = await caseNamed('macros-and-cells');
		const [cell, macros] = await offered(files);
		const result = await mergeWorkbookSnapshots(...files, {
			choices: { [cell!.id]: 'theirs', [macros!.id]: 'mine' },
		});
		if (result.status !== 'merged') throw new Error(JSON.stringify(result));
		expect(getCell((await loadXlsx(result.bytes)).sheets[0]!, 3, 0)?.value).toBe('Their value');
		expect((await macroSnapshot(result.bytes)).content).toBe(
			(await macroSnapshot(files[1])).content,
		);
	});

	it('is asked again for a choice that was made for other macros', async () => {
		const files = await caseNamed('macros-project');
		const [other] = await offered(await caseNamed('macros-sheet-added-with-module'));
		const result = await mergeWorkbookSnapshots(...files, { choices: { [other!.id]: 'mine' } });
		expect(result.status).toBe('unresolved');
		const { overlap } = await mergeMacros(files);
		expect(result).toMatchObject({ overlaps: [{ part: overlap!.part, where: 'Macros' }] });
	});

	it('offers a version that lost its macros even where the other one changed nothing', async () => {
		const [base, removed] = await caseNamed('macros-removed-by-one');
		const files = [base, base, removed] as const;
		expect((await offered(files)).map(({ where }) => where)).toEqual(['Macros']);
	});

	it('is about the whole file where a sheet has lost its module', async () => {
		const files = await detachedFiles();
		const [whole, ...others] = await offered(files);
		expect([whole!.where, others.length]).toEqual(['Whole document', 0]);
		for (const [side, file] of [
			['mine', files[1]],
			['theirs', files[2]],
		] as const)
			expect(
				await mergeWorkbookSnapshots(...files, { choices: { [whole!.id]: side } }),
				side,
			).toEqual({ status: 'merged', bytes: file });
	});

	it('never keeps a signature on code that it was not made for', async () => {
		const result = await mergeWorkbookSnapshots(...(await staleFiles()));
		expect(result).toEqual({
			status: 'unresolved',
			issues: ['The edited VBA project still carries a signature from the original project.'],
		});
	});
});
