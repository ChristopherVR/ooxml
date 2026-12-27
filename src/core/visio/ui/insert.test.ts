import { describe, expect, it } from 'vitest';
import type { VisioDocument, VisioPage, VisioShape } from '../model';
import type { VisioHyperlink } from '../shape-metadata';
import { emf, record } from '../emf-admission.test-fixtures';
import { inspectVisioPicture } from '../media';
import {
	normalizeVisioHyperlinkAddress,
	visioFollowTarget,
	visioChartObjectInsertCommand,
	visioPictureInsertCommand,
} from './insert';

const page = (patch: Partial<VisioPage> = {}): VisioPage =>
	({
		id: '0',
		name: 'Page-1',
		width: 8.5,
		height: 11,
		shapes: [],
		connectors: [],
		isBackground: false,
		...patch,
	}) as VisioPage;
const image = new Uint8Array([1]);

describe('chart object placement', () => {
	it('centres a 640 x 400 pixel chart and keeps its aspect ratio on a small page', () => {
		const workbook = new Uint8Array([1]);
		expect(visioChartObjectInsertCommand(page(), workbook, undefined)).toMatchObject({
			type: 'insert-chart-object',
			shapeId: '1',
			x: 4.25,
			y: 5.5,
		});
		const small = visioChartObjectInsertCommand(page({ width: 5, height: 5 }), workbook, undefined);
		expect(small.width).toBeCloseTo(4);
		expect(small.width / small.height).toBeCloseTo(1.6);
	});
	it('converts to drawing inches on scaled pages and carries the preview', () => {
		const preview = new Uint8Array([2]);
		const command = visioChartObjectInsertCommand(
			page({
				drawingToPageScale: 0.5,
				shapes: [{ id: '7', children: [] } as unknown as VisioShape],
			}),
			new Uint8Array([1]),
			preview,
		);
		expect(command).toMatchObject({ shapeId: '8', x: 8.5, y: 11, preview });
		expect(() =>
			visioChartObjectInsertCommand(page({ width: 0 }), new Uint8Array([1]), undefined),
		).toThrow(/unusable/);
	});
});

describe('picture placement', () => {
	it('centres the natural 96 DPI size and keeps the aspect ratio when scaling to the page', () => {
		expect(
			visioPictureInsertCommand(page(), { pixelWidth: 192, pixelHeight: 96 }, image),
		).toMatchObject({
			type: 'insert-picture',
			shapeId: '1',
			x: 4.25,
			y: 5.5,
			width: 2,
			height: 1,
		});
		const big = visioPictureInsertCommand(page(), { pixelWidth: 9600, pixelHeight: 4800 }, image);
		expect(big.width).toBeCloseTo(6.8);
		expect(big.width / big.height).toBeCloseTo(2);
	});
	it('takes the size a metafile was made for, not the pixels of the screen it was recorded on', () => {
		// 80 by 50 mm, recorded on a screen of 3,840 pixels and 597 mm.
		const bytes = emf([record(43, [0, 0, 90, 90])]);
		const view = new DataView(bytes.buffer);
		for (const [at, value] of [
			[32, 8000],
			[36, 5000],
			[72, 3840],
			[76, 2160],
			[80, 597],
			[84, 336],
		])
			view.setInt32(at!, value!, true);
		const info = inspectVisioPicture(bytes);
		expect([info.pixelWidth, info.pixelHeight]).toEqual([515, 321]);
		const { width, height } = visioPictureInsertCommand(page(), info, bytes);
		expect(width).toBeCloseTo(3.1496, 4);
		expect(height).toBeCloseTo(1.9685, 4);
	});
	it('converts to drawing inches on scaled pages and allocates a free shape ID', () => {
		const shapes = [{ id: '7', children: [] } as unknown as VisioShape];
		const command = visioPictureInsertCommand(
			page({ drawingToPageScale: 0.5, shapes }),
			{ pixelWidth: 96, pixelHeight: 96 },
			image,
		);
		expect(command).toMatchObject({ shapeId: '8', x: 8.5, y: 11, width: 2, height: 2 });
	});
});

describe('link helpers', () => {
	it('normalises bare hosts and e-mail addresses only', () => {
		expect(normalizeVisioHyperlinkAddress(' example.com/a ')).toBe('https://example.com/a');
		expect(normalizeVisioHyperlinkAddress('me@example.com')).toBe('mailto:me@example.com');
		expect(normalizeVisioHyperlinkAddress('http://x.test')).toBe('http://x.test');
		expect(normalizeVisioHyperlinkAddress('notes.txt')).toBe('notes.txt');
		expect(normalizeVisioHyperlinkAddress('')).toBe('');
	});
	it('follows the default visible link to a URL or an existing page, never an unresolved one', () => {
		const link = (target: VisioHyperlink['target'], extra: Partial<VisioHyperlink> = {}) =>
			({ id: '1', name: 'Row_1', target, ...extra }) as VisioHyperlink;
		const document = { pages: [page(), page({ id: '1', name: 'Details' })] } as VisioDocument;
		const shape = (hyperlinks: VisioHyperlink[]) => ({ hyperlinks }) as VisioShape;
		expect(
			visioFollowTarget(
				document,
				shape([
					link({ kind: 'external', href: 'https://a.test/' }),
					link({ kind: 'internal', subAddress: 'details/Sheet.1' }, { default: true }),
				]),
			),
		).toEqual({ kind: 'page', index: 1 });
		expect(
			visioFollowTarget(document, shape([link({ kind: 'external', href: 'https://a.test/' })])),
		).toEqual({ kind: 'external', href: 'https://a.test/' });
		expect(
			visioFollowTarget(document, shape([link({ kind: 'unresolved', reason: 'x' })])),
		).toBeUndefined();
		expect(
			visioFollowTarget(
				document,
				shape([link({ kind: 'external', href: 'https://a.test/' }, { invisible: true })]),
			),
		).toBeUndefined();
		expect(
			visioFollowTarget(document, shape([link({ kind: 'internal', subAddress: 'Nope' })])),
		).toBeUndefined();
	});
});
