import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx, newShape, saveDocx, type InlineImage } from '../index';
import { createFakeMeasurer, layoutDocument, layoutDocumentModel } from './index';
import type { LayoutDocumentInput, LayoutFloat, LayoutParagraph } from './input';

const measurer = createFakeMeasurer();

describe('relative sizing of floating drawings', () => {
	it('saves and reopens independent group sizes, then paints at the laid-out extent', async () => {
		const image: InlineImage = {
			relId: '',
			partName: '',
			contentType: 'application/octet-stream',
			widthPx: 64,
			heightPx: 48,
			shape: {
				...newShape('rect'),
				groupExtent: { xPx: 0, yPx: 0, widthPx: 64, heightPx: 48 },
				groupChildren: [{ xPx: 8, yPx: 4, widthPx: 40, heightPx: 32, shape: newShape('rect') }],
			},
			anchored: true,
			placement: {
				wrap: 'none',
				behindText: true,
				relativeFrom: 'page',
				relativeFromV: 'margin',
				align: 'center',
				alignV: 'bottom',
				relativeSize: {
					width: { from: 'page', fraction: 0.5 },
					height: { from: 'topMargin', fraction: 0.75 },
				},
			},
		};
		const model = createDocument();
		const paragraph = model.blocks[0];
		if (paragraph?.type !== 'paragraph') throw new Error('Missing paragraph');
		paragraph.runs = [{ text: '', image }];
		const opened = await loadDocx(await saveDocx(model));
		const reopened = opened.model.blocks[0];
		expect(reopened?.type === 'paragraph' && reopened.runs[0]?.image).toMatchObject({
			widthPx: 64,
			heightPx: 48,
			placement: { relativeSize: image.placement?.relativeSize },
		});
		const page = layoutDocumentModel(opened.model, measurer).pages[0]!;
		const widthPx = page.widthPx / 2;
		const heightPx = page.marginTopPx * 0.75;
		const [placed] = page.floats ?? [];
		expect(placed).toMatchObject({
			widthPx,
			heightPx,
			xPx: (page.widthPx - widthPx) / 2,
			yPx: page.heightPx - page.marginBottomPx - heightPx,
		});
		expect(placed?.chart?.svg).toContain(`viewBox="0 0 ${widthPx} ${heightPx}"`);
	});

	it('lets fit-shape-to-text set the height of a horizontal text box', () => {
		const model = createDocument();
		const para = model.blocks[0];
		if (para?.type !== 'paragraph') throw new Error('Missing paragraph');
		const image: InlineImage = {
			relId: '',
			partName: '',
			contentType: 'application/octet-stream',
			widthPx: 130,
			heightPx: 90,
			shape: newShape('rect'),
			anchored: true,
			placement: { wrap: 'square' },
			textBoxContent: {
				autofit: 'shape',
				blocks: [{ type: 'paragraph', id: 'text', runs: [{ text: 'Text inside this text box' }] }],
			},
		};
		para.runs = [{ text: '', image }];
		const ordinary = layoutDocumentModel(model, measurer).pages[0]?.floats?.[0];
		image.placement = {
			wrap: 'square',
			relativeSize: { height: { from: 'page', fraction: 0.45 } },
		};
		const sized = layoutDocumentModel(model, measurer).pages[0]?.floats?.[0];
		expect(ordinary?.heightPx).toBeLessThan(85);
		expect(sized?.heightPx).toBe(ordinary?.heightPx);
		image.placement.relativeSize!.width = { from: 'page', fraction: 0.5 };
		const wide = layoutDocumentModel(model, measurer).pages[0]?.floats?.[0];
		expect(wide?.widthPx).toBeGreaterThan(130);
		expect(wide?.heightPx).toBeLessThan(ordinary?.heightPx ?? 0);
		expect(wide?.heightPx).toBe(wide?.textBoxLayout?.heightPx);
	});

	const page = {
		widthPx: 800,
		heightPx: 1000,
		marginTopPx: 120,
		marginRightPx: 96,
		marginBottomPx: 160,
		marginLeftPx: 48,
	};
	const float: LayoutFloat = {
		partName: 'word/media/image.png',
		contentType: 'image/png',
		widthPx: 100,
		heightPx: 60,
		relativeFromH: 'page',
		relativeFromV: 'page',
		alignH: 'center',
		alignV: 'center',
		relativeSize: {
			width: { from: 'insideMargin', fraction: 0.5 },
			height: { from: 'insideMargin', fraction: 0.5 },
		},
	};
	const paragraph = (id: string, drawing: LayoutFloat): LayoutParagraph => ({
		kind: 'paragraph',
		id,
		runs: [{ text: 'Anchor' }],
		floats: [drawing],
	});
	it('uses alternate side margins on facing pages, as measured in Word', () => {
		const input: LayoutDocumentInput = {
			sections: [
				{
					page,
					blocks: [
						paragraph('odd', float),
						{ ...paragraph('even', { ...float }), pageBreakBefore: true },
					],
				},
			],
		};
		expect(layoutDocument(input, measurer).pages.map((sheet) => sheet.floats?.[0])).toEqual([
			expect.objectContaining({ widthPx: 24, heightPx: 80, xPx: 388, yPx: 460 }),
			expect.objectContaining({ widthPx: 48, heightPx: 60, xPx: 376, yPx: 470 }),
		]);
	});

	it('uses the page for size and the cell for placement', () => {
		const drawing: LayoutFloat = {
			...float,
			relativeSize: { width: { from: 'page', fraction: 0.5 } },
			relativeFromV: 'margin',
			alignV: 'top',
		};
		const input: LayoutDocumentInput = {
			sections: [
				{
					page,
					blocks: [
						{
							kind: 'table',
							id: 'table',
							widthPx: 240,
							rows: [{ cells: [{ widthPx: 240, paragraphs: [paragraph('cell', drawing)] }] }],
						},
					],
				},
			],
		};
		expect(layoutDocument(input, measurer).pages[0]?.floats?.[0]).toMatchObject({
			inCell: true,
			widthPx: 400,
			heightPx: 60,
			xPx: -32,
			yPx: 120,
		});
	});
});
