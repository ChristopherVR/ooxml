import type { PptxElement } from 'ooxml-core/pptx';
import { describe, expect, it, vi } from 'vitest';

import { applyRibbonGalleryItem, buildRibbonGallery } from './gallery-registry';
import type { RibbonGalleryContext, RibbonGalleryDescriptor } from './gallery-types';
import { CONTEXTUAL_TAB_GROUPS } from './gallery-placements';
import { createTableBorderPen, DEFAULT_TABLE_BORDER_PEN, penWeightText } from './table-border-pen';

const table = {
	id: 't1',
	type: 'table',
	x: 0,
	y: 0,
	width: 100,
	height: 40,
	tableData: { columnWidths: [1], rows: [{ height: 20, cells: [{ text: 'a' }] }] },
} as unknown as PptxElement;

const applied = (descriptor: RibbonGalleryDescriptor) =>
	descriptor.sections.flatMap((section) =>
		section.items.filter((item) => item.applied).map((item) => item.id),
	);

describe('Table Design > Draw Borders', () => {
	it('sits after Table Styles with the pen and its two tools', () => {
		const groups = CONTEXTUAL_TAB_GROUPS.tableDesign;
		expect(groups.map((group) => group.group)).toStrictEqual([
			'tableDesign.tableStyles',
			'tableDesign.drawBorders',
		]);
		expect(groups[1]?.galleries.map((placement) => placement.gallery)).toStrictEqual([
			'tablePenStyle',
			'tablePenWeight',
			'tablePenColor',
			'tableDrawTable',
			'tableEraser',
		]);
	});

	it('lists the pen dashes and weights as labelled lists marking the current pen', () => {
		const tablePen = createTableBorderPen();
		const ctx: RibbonGalleryContext = { element: table, tablePen };
		const style = buildRibbonGallery('tablePenStyle', ctx);
		expect(style.sections[0]).toMatchObject({ list: true, columns: 1 });
		expect(style.sections[0]?.items.map((item) => item.label)).toStrictEqual([
			'Solid',
			'Round Dot',
			'Square Dot',
			'Dash',
			'Dash Dot',
			'Long Dash',
			'Long Dash Dot',
			'Long Dash Dot Dot',
		]);
		expect(applied(style)).toStrictEqual(['solid']);
		const weight = buildRibbonGallery('tablePenWeight', ctx);
		expect(weight.sections[0]?.items.map((item) => item.label)).toStrictEqual([
			'¼ pt',
			'½ pt',
			'¾ pt',
			'1 pt',
			'1½ pt',
			'2¼ pt',
			'3 pt',
			'4½ pt',
			'6 pt',
		]);
		expect(weight.sections[0]?.items[4]).toMatchObject({
			labelKey: 'pptx.gallery.tableDesign.penWeight.value',
			labelParams: { weight: '1½' },
		});
		expect(applied(weight)).toStrictEqual(['1']);
		expect(buildRibbonGallery('tablePenStyle', { element: null }).disabled).toBe(true);
	});

	it('changes the pen, not the slide, and tells a live gallery', () => {
		const tablePen = createTableBorderPen();
		const ctx: RibbonGalleryContext = { element: table, tablePen };
		const descriptor = buildRibbonGallery('tablePenStyle', ctx);
		const listener = vi.fn();
		const unsubscribe = descriptor.live?.subscribe(listener);
		expect(applyRibbonGalleryItem('tablePenStyle', 'dashDot', ctx)).toBeNull();
		expect(listener).toHaveBeenCalledOnce();
		expect(applied(descriptor.live!.rebuild())).toStrictEqual(['dashDot']);
		applyRibbonGalleryItem('tablePenWeight', '4.5', ctx);
		expect(tablePen.get()).toStrictEqual({ dash: 'dashDot', weight: 4.5, color: '#000000' });
		unsubscribe?.();
		applyRibbonGalleryItem('tablePenWeight', '6', ctx);
		expect(listener).toHaveBeenCalledTimes(2);
		expect(applyRibbonGalleryItem('tablePenWeight', '7', ctx)).toBeNull();
		expect(tablePen.get().weight).toBe(6);
	});

	it('picks the pen colour from the shared colour picker', () => {
		const tablePen = createTableBorderPen();
		const remembered: string[] = [];
		const ctx: RibbonGalleryContext = {
			element: table,
			tablePen,
			themeColorMap: { accent1: '#4472c4', bg1: '#ffffff', tx1: '#000000' },
			recentColors: ['#123456'],
			rememberColor: (hex) => remembered.push(hex),
		};
		const color = buildRibbonGallery('tablePenColor', ctx);
		expect(color.sections.map((section) => section.id)).toContain('standard');
		expect(color.sections.map((section) => section.id)).toContain('recent');
		expect(color.footer?.map((action) => [action.id, action.input])).toStrictEqual([
			['moreColors', 'color'],
			['eyedropper', 'eyedropper'],
		]);
		applyRibbonGalleryItem('tablePenColor', 'standard-darkBlue', ctx);
		expect(tablePen.get().color).toBe('#002060');
		expect(applied(buildRibbonGallery('tablePenColor', ctx))).toStrictEqual(['standard-darkBlue']);
		applyRibbonGalleryItem('tablePenColor', 'moreColors', ctx, '#ABCDEF');
		expect(tablePen.get()).toMatchObject({ color: '#abcdef' });
		expect(remembered).toStrictEqual(['#abcdef']);
	});

	it('keeps a pen of its own values, rejecting a broken one', () => {
		const pen = createTableBorderPen({ dash: 'wavy' as never, weight: -1, color: 'red' });
		expect(pen.get()).toStrictEqual(DEFAULT_TABLE_BORDER_PEN);
		expect(penWeightText(0.25)).toBe('¼');
		expect(penWeightText(2.25)).toBe('2¼');
		expect(penWeightText(3)).toBe('3');
	});
});
