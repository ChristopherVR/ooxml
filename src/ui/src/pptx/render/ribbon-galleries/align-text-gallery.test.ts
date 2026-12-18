import type { PptxElement, PptxTableData } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { applyRibbonGalleryItem, buildRibbonGallery } from './gallery-registry';

const shape = (textStyle?: Record<string, unknown>): PptxElement =>
	({
		id: 's1',
		type: 'shape',
		x: 0,
		y: 0,
		width: 100,
		height: 50,
		text: 'Hi',
		textStyle,
	}) as unknown as PptxElement;

const table = (): PptxElement => {
	const cell = (text: string) => ({ text });
	const data: PptxTableData = {
		columnWidths: [0.5, 0.5],
		rows: [{ height: 20, cells: [cell('a'), cell('b')] }],
	};
	return { id: 't1', type: 'table', x: 0, y: 0, width: 100, height: 20, tableData: data } as never;
};

const applied = (ctx: Parameters<typeof buildRibbonGallery>[1]) =>
	buildRibbonGallery('alignText', ctx)
		.sections[0]?.items.filter((item) => item.applied)
		.map((item) => item.id);

describe('Home > Align Text', () => {
	it('offers the six anchors and marks the current one', () => {
		expect(buildRibbonGallery('alignText', { element: shape() }).sections[0]?.items).toHaveLength(
			6,
		);
		expect(applied({ element: shape() })).toStrictEqual(['top']);
		expect(applied({ element: shape({ vAlign: 'bottom', anchorCenter: true }) })).toStrictEqual([
			'bottomCentered',
		]);
		expect(buildRibbonGallery('alignText', { element: null }).disabled).toBe(true);
	});

	it('writes the body anchor and anchorCtr onto a shape', () => {
		const result = applyRibbonGalleryItem('alignText', 'middleCentered', { element: shape() });
		expect(result?.kind).toBe('element');
		const style = (result as { patch: { textStyle: Record<string, unknown> } }).patch.textStyle;
		expect(style).toMatchObject({ vAlign: 'middle', anchorCenter: true });
		const plain = applyRibbonGalleryItem('alignText', 'bottom', {
			element: shape({ vAlign: 'middle', anchorCenter: true }),
		});
		expect(
			(plain as { patch: { textStyle: Record<string, unknown> } }).patch.textStyle,
		).toMatchObject({ vAlign: 'bottom', anchorCenter: false });
		expect(applyRibbonGalleryItem('alignText', 'nope', { element: shape() })).toBeNull();
	});

	it('writes the anchor on the selected cells only', () => {
		const ctx = { element: table(), selectedTableCells: [{ row: 0, column: 1 }] };
		const result = applyRibbonGalleryItem('alignText', 'topCentered', ctx);
		const data = (result as { patch: { tableData: PptxTableData } }).patch.tableData;
		expect(data.rows[0]?.cells[0]?.style).toBeUndefined();
		expect(data.rows[0]?.cells[1]?.style).toMatchObject({ vAlign: 'top', anchorCtr: true });
		expect(applied({ ...ctx, element: { ...ctx.element } as PptxElement })).toStrictEqual(['top']);
	});
});
