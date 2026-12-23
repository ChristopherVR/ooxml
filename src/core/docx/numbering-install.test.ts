import { describe, expect, it } from 'vitest';
import {
	createListDefinition,
	resolveNumberingLevel,
	stylesForApply,
	withInstalledLists,
	type StyleCatalogs,
} from './index';
import type { NumberingCatalog, NumberingLevelDefinition } from './numbering-model';

const level = (lvlText: string): NumberingLevelDefinition => ({
	level: 0,
	start: 1,
	numFmt: 'decimal',
	lvlText,
	paragraphStyleId: 'ListNumber',
});
const catalogOf = (...texts: string[]): NumberingCatalog =>
	texts.reduce<NumberingCatalog | undefined>(
		(catalog, text) => createListDefinition(catalog, [level(text)]).catalog,
		undefined,
	)!;
const marks = (catalog: NumberingCatalog | undefined) =>
	Object.keys(catalog?.nums ?? {}).map(
		(numId) => `${numId} ${resolveNumberingLevel(catalog!, numId, 0)?.lvlText}`,
	);

describe('a list that comes with a style', () => {
	it('keeps its number where that is free', () => {
		const { catalog, numIds } = withInstalledLists(undefined, catalogOf('S'));
		expect(marks(catalog)).toEqual(['1 S']);
		expect(numIds.size).toBe(0);
		// Again, as every change of the styles does.
		expect(withInstalledLists(catalog, catalogOf('S')).catalog).toBe(catalog);
	});

	it('takes neither the number nor the definition of another list', () => {
		const here = catalogOf('A');
		const { catalog, numIds } = withInstalledLists(here, catalogOf('S'));
		expect(marks(catalog)).toEqual(['1 A', '2 S']);
		expect([...numIds]).toEqual([[1, 2]]);
		expect(marks(here)).toEqual(['1 A']);
		const again = withInstalledLists(catalog, catalogOf('S'));
		expect(again.catalog).toBe(catalog);
		expect([...again.numIds]).toEqual([[1, 2]]);
	});

	it('gets an id of its own in a shared document, where others can bring that number too', () => {
		const here: NumberingCatalog = { ...catalogOf('A'), shared: true };
		const sent = { ...catalogOf('S'), nums: { '7': { id: '7', abstractNumId: '0' } } };
		const { catalog, numIds } = withInstalledLists(here, sent);
		const numId = numIds.get(7)!;
		expect(numId).toBeGreaterThanOrEqual(2 ** 31);
		expect(marks(catalog)).toEqual(['1 A', `${numId} S`]);
		const again = withInstalledLists(catalog, sent);
		expect(again.catalog).toBe(catalog);
		expect(again.numIds.get(7)).toBe(numId);
	});

	it.each([undefined, true] as const)(
		'installs the list of a built-in style (shared: %s)',
		(shared) => {
			const here: NumberingCatalog = { ...catalogOf('A'), ...(shared && { shared }) };
			const applied = stylesForApply<StyleCatalogs>({}, undefined, 'ListNumber', here)!;
			const { numId } = applied.paragraphStyles!.styles.ListNumber!.numbering!;
			const { catalog, numIds } = withInstalledLists(here, applied.numberingToInstall!);
			const own = numIds.has(numId) ? numIds.get(numId) : numId;
			expect(own! >= 2 ** 31).toBe(shared === true);
			expect(marks(catalog)).toEqual(['1 A', `${own} %1.`]);
		},
	);

	it('takes no definition of a list with another number', () => {
		const sent = catalogOf('S');
		const { catalog } = withInstalledLists(catalogOf('A'), {
			...sent,
			nums: { '7': { id: '7', abstractNumId: '0' } },
		});
		expect(marks(catalog)).toEqual(['1 A', '7 S']);
	});

	it.each([
		['has no definition', { nums: { '3': { id: '3', abstractNumId: '9' } }, abstractNums: {} }],
		['is no list', { nums: { '3': { id: '3', abstractNumId: '0' } }, abstractNums: { '0': 5 } }],
		[
			'has a level that cannot be',
			{
				nums: { '3': { id: '3', abstractNumId: '0' } },
				abstractNums: { '0': { id: '0', levels: { 0: { ...level('S'), numFmt: 'none at all' } } } },
			},
		],
		['has no number', { nums: { ['__proto__']: null, '3': null }, abstractNums: null }],
	])('is left out when it %s', (_name, sent) => {
		const here = catalogOf('A');
		const { catalog, numIds } = withInstalledLists(here, {
			...sent,
			warnings: [],
		} as unknown as NumberingCatalog);
		expect(catalog).toBe(here);
		expect(numIds.has(3)).toBe(true);
		expect(numIds.get(3)).toBeUndefined();
	});
});
