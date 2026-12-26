import type { PptxThemeColorScheme, TablePptxElement } from 'ooxml-core/pptx';
import { beforeAll, describe, expect, it } from 'vitest';

import { loadOnDemand } from '../../on-demand-loader';
import { tableFrameCss } from '../table-style';
import { applyRibbonGalleryItem, buildRibbonGallery } from './gallery-registry';
import type { RibbonGalleryContext } from './gallery-types';

const table = (): TablePptxElement => ({
	id: 't1',
	type: 'table',
	x: 0,
	y: 0,
	width: 200,
	height: 80,
	tableData: {
		columnWidths: [0.5, 0.5],
		rows: [0, 1].map((r) => ({ height: 40, cells: [{ text: `${r}0` }, { text: `${r}1` }] })),
	},
});

function pick(element: TablePptxElement, item: string, extra: Partial<RibbonGalleryContext> = {}) {
	const result = applyRibbonGalleryItem('tableEffects', item, { element, ...extra });
	if (result?.kind !== 'element') throw new Error('expected an element result');
	return { ...element, ...result.patch } as TablePptxElement;
}
const applied = (element: TablePptxElement) =>
	buildRibbonGallery('tableEffects', { element }).sections.flatMap((section) =>
		section.items.filter((item) => item.applied).map((item) => item.id),
	);

beforeAll(async () => void (await loadOnDemand()), 120_000);

describe('Table Design > Effects', () => {
	it('offers Cell Bevel, Shadow and Reflection, with nothing applied on a plain table', () => {
		const gallery = buildRibbonGallery('tableEffects', { element: table() });
		expect(gallery.sections.map((section) => section.id)).toEqual([
			'bevel',
			'shadow',
			'reflection',
		]);
		expect(gallery.sections.map((section) => section.items.length)).toEqual([13, 24, 10]);
		expect(applied(table())).toEqual(['bevel-none', 'shadow-none', 'reflection-none']);
		expect(buildRibbonGallery('tableEffects', { element: null }).disabled).toBe(true);
	});

	it('keeps shadow and reflection apart, in schema order, and draws both on the frame', () => {
		const ids = buildRibbonGallery('tableEffects', { element: table() }).sections;
		const [shadow, reflection] = [ids[1]!.items[1]!.id, ids[2]!.items[1]!.id];
		const both = pick(pick(table(), reflection), shadow);
		expect(both.tableData!.tableEffects!.map(({ kind }) => kind)).toEqual([
			'outerShdw',
			'reflection',
		]);
		expect(applied(both)).toEqual(['bevel-none', shadow, reflection]);
		const css = tableFrameCss(both.tableData, { colorScheme: {} as PptxThemeColorScheme });
		expect(css.boxShadow).toMatch(/rgba\(0, ?0, ?0, ?0\.4\)/u);
		expect(css.WebkitBoxReflect).toMatch(/^below 0\.0px linear-gradient/u);
		const none = pick(pick(both, 'shadow-none'), 'reflection-none');
		expect(none.tableData!.tableEffects).toEqual([]);
		expect(tableFrameCss(none.tableData)).toEqual({});
	});

	it('applies and draws inner and perspective shadows on the table frame', () => {
		const shadowItems = buildRibbonGallery('tableEffects', { element: table() }).sections[1]!.items;
		const innerId = shadowItems.find((item) => item.id.startsWith('shadow-inner-'))!.id;
		const perspId = shadowItems.find((item) => item.id.startsWith('shadow-perspective-'))!.id;

		const withInner = pick(table(), innerId);
		expect(withInner.tableData!.tableEffects!.map(({ kind }) => kind)).toEqual(['innerShdw']);
		expect(applied(withInner)).toContain(innerId);
		expect(
			tableFrameCss(withInner.tableData, { colorScheme: {} as PptxThemeColorScheme }).boxShadow,
		).toMatch(/^inset /u);

		const withPersp = pick(withInner, perspId);
		expect(withPersp.tableData!.tableEffects!.map(({ kind }) => kind)).toEqual(['outerShdw']);
		expect(applied(withPersp)).toContain(perspId);
		expect(
			tableFrameCss(withPersp.tableData, { colorScheme: {} as PptxThemeColorScheme }).boxShadow,
		).toMatch(/rgba\(0, ?0, ?0,/u);
	});

	it('bevels the selected cells, or every cell', () => {
		const one = pick(table(), 'bevel-cross', { selectedTableCells: [{ row: 0, column: 1 }] });
		const bevels = (element: TablePptxElement) =>
			element.tableData!.rows.flatMap((row) =>
				row.cells.map((cell) => cell.style?.cell3D?.bevelPreset),
			);
		expect(bevels(one)).toEqual([undefined, 'cross', undefined, undefined]);
		const all = pick(one, 'bevel-circle');
		expect(new Set(bevels(all))).toEqual(new Set(['circle']));
		expect(bevels(pick(all, 'bevel-none')).some(Boolean)).toBe(false);
	});
});
