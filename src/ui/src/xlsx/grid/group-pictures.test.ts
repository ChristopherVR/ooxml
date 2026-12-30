// @vitest-environment jsdom
import { encodePng } from 'ooxml-core/drawingml';
import {
	createEditSession,
	createWorkbook,
	loadXlsx,
	loadXlsxGeometryEngine,
	loadXlsxShapePaintEngine,
	pictureAnchorAt,
	saveXlsx,
	type Workbook,
} from 'ooxml-core/xlsx';
import { expect, it } from 'vitest';
import { DrawingLayer } from './drawings';
import { GridView } from './grid-view';
import { createTestContext } from './test-context';

async function painted(book: Workbook) {
	const ctx = createTestContext(await loadXlsx(await saveXlsx(book)));
	const container = document.createElement('div');
	ctx.root.append(container);
	const view = new GridView(ctx, container);
	const layer = new DrawingLayer(view);
	try {
		layer.render();
		return {
			fills: [...container.querySelectorAll('.xg-obj feColorMatrix')].map((m) =>
				m.getAttribute('values'),
			),
			crops: [...container.querySelectorAll('.xg-obj pattern image')].map(
				(image) => Number(image.getAttribute('x')) / Number(image.getAttribute('width')),
			),
			plain: container.querySelectorAll('.xg-obj image:not(pattern image)').length,
		};
	} finally {
		layer.destroy();
		view.destroy();
		ctx.root.host.remove();
	}
}

it('uses the workbook theme for Graphics Fill in a group after save, theme change and undo', async () => {
	await Promise.all([loadXlsxGeometryEngine(), loadXlsxShapePaintEngine()]);
	const book = createWorkbook();
	const edit = createEditSession(book);
	const png = encodePng(1, 1, Uint8Array.of(10, 20, 30));
	const svg = new TextEncoder().encode(
		'<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"><rect width="10" height="10"/></svg>',
	);
	const anchor = (col: number) => pictureAnchorAt({ row: 1, col }, 48, 48);
	edit.addImage(0, png, 'image/png', anchor(0), 'Icon', svg);
	edit.addImage(0, png, 'image/png', anchor(2), 'Plain');
	edit.editPictureEffects(0, 0, {
		standard: { name: 'clrRepl', colors: [{ kind: 'scheme', value: 'accent1', transforms: [] }] },
	});
	edit.setPictureCrop(0, 0, { cropLeft: 0.25 });
	const single = await painted(book);
	expect(single.fills).toHaveLength(1);
	expect(edit.groupDrawings(0, [0, 1], 'Both')).toBe(0);
	const grouped = await painted(book);
	expect(grouped.fills).toEqual(single.fills);
	expect(grouped.crops[0]).toBeCloseTo(-0.25);
	expect(grouped.plain).toBe(1);
	edit.setTheme({ colors: book.theme.colors.map((v, i) => (i === 4 ? 'FF0000' : v)) });
	expect((await painted(book)).fills).toEqual(['0 0 0 0 1 0 0 0 0 0 0 0 0 0 0 0 0 0 1 0']);
	edit.undo();
	expect(await painted(book)).toEqual(grouped);
	edit.undo();
	expect(await painted(book)).toEqual(single);
	edit.redo();
	expect(await painted(book)).toEqual(grouped);
});
