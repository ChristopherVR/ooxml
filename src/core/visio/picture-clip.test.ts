import { readFileSync } from 'node:fs';
import { describe, expect, it, vi } from 'vitest';
import { parseXml } from '../xml/index';
import type { VisioShape } from './model';
import { normalizeVisioPageGeometry } from './page-scale';
import { parseVsdx } from './parser';
import { VISIO_PICTURE_CLIP_LIMITS, visioPictureClip } from './picture-clip';
import { readSheet } from './sheet';
import { cell, row, section, xml } from './test-fixtures';
import native from './__fixtures__/picture-clipping-native.json';

const line = (index: number, x: number | string, y: number | string, type = 'LineTo') =>
	row(index, type, cell('X', x) + cell('Y', y));
const triangle = (index = 0, cells = '') =>
	section('Geometry', cells + line(1, 0, 0, 'MoveTo') + line(2, 2, 0) + line(3, 1, 1), index);
function clip(contents: string, consume = () => {}) {
	const report = vi.fn();
	const sheet = readSheet(parseXml(xml('Shape', contents)).documentElement);
	const path = visioPictureClip(sheet, 2, 1, report, consume, () => {});
	return { path, codes: report.mock.calls.map(([code]) => code) };
}
const TRIANGLE = 'M 0 0 L 2 0 L 1 1';

describe('ClippingPath of a picture', () => {
	it('clips the pictures Visio clips and leaves the others in their frame', async () => {
		const url = new URL('./__fixtures__/picture-clipping-native.vsdx', import.meta.url);
		const document = await parseVsdx(new Uint8Array(readFileSync(url)));
		const shapes = new Map(document.pages[0]!.shapes.map((shape) => [shape.nameU, shape]));
		// Clipped, yet the outline or the placement decides about the corner on its own.
		const own = new Set(['ring', 'flipped-y', 'rectangle-section']);
		for (const [name, corner] of Object.entries(native)) {
			// Metafiles are converted by the host, which this test has none of.
			if (name.startsWith('vector')) continue;
			const outline = shapes.get(name)!.pictureClip;
			expect([name, outline !== undefined]).toEqual([name, own.has(name) || !corner]);
		}
		expect(shapes.get('text-value')!.pictureClip).toBe(
			'M 1.2 0.45 A 0.6 0.45 0 0 1 0 0.45 A 0.6 0.45 0 0 1 1.2 0.45 Z',
		);
		expect(document.diagnostics.map((note) => note.code)).not.toContain(
			'unsupported-image-clipping',
		);
	});

	it('takes the named section whatever its own flags are', () => {
		const flags = cell('NoShow', 1) + cell('NoFill', 1) + cell('NoLine', 1);
		const named = cell('ClippingPath', 'Geometry2.Path');
		const rectangle = section('Geometry', line(1, 0, 0, 'MoveTo') + line(2, 5, 5));
		expect(clip(named + rectangle + triangle(1, flags))).toEqual({ path: TRIANGLE, codes: [] });
	});

	it.each([
		['path data', 'M 0 0 L 1 0 L 1 1 Z'],
		['no such section', 'Geometry7.Path'],
		['no section zero', 'Geometry0.Path'],
		['another shape', 'Sheet.5!Geometry1.Path'],
		['a reference', '0'],
		['a huge number', `Geometry${'9'.repeat(40)}.Path`],
		['a huge text', `Geometry${'0'.repeat(1_000_000)}1.Path`],
	])('keeps the frame for %s', (_name, value) => {
		expect(clip(cell('ClippingPath', value) + triangle())).toEqual({ path: undefined, codes: [] });
	});

	it('keeps the frame for an error value, a deleted section and a lone start point', () => {
		const named = cell('ClippingPath', 'Geometry1.Path');
		const frame = { path: undefined, codes: [] };
		expect(clip(named.replace('/>', ' E="#N/A"/>') + triangle())).toEqual(frame);
		expect(clip(named + '<Section N="Geometry" IX="0" Del="1"/>')).toEqual(frame);
		expect(clip(named + section('Geometry', line(1, 0, 0, 'MoveTo')))).toEqual(frame);
	});

	it('reports an outline it cannot draw or that is out of bounds', () => {
		const named = cell('ClippingPath', 'Geometry1.Path');
		const refused = { path: undefined, codes: ['unsupported-image-clipping'] };
		const start = line(1, 0, 0, 'MoveTo');
		expect(clip(named + section('Geometry', start + line(2, 1, 1, 'Mystery')))).toEqual(refused);
		expect(clip(named + section('Geometry', start + line(2, 1e7, 1) + line(3, 1, 1)))).toEqual(
			refused,
		);
		const many = Array.from({ length: VISIO_PICTURE_CLIP_LIMITS.maxCommands }, (_, index) =>
			line(index + 2, index % 7, index % 5),
		);
		expect(clip(named + section('Geometry', start + many.join('')))).toEqual(refused);
		expect(clip(named + section('Geometry', start + many.slice(1).join(''))).codes).toEqual([]);
	});

	it('reports an outline it would have to guess', () => {
		const named = cell('ClippingPath', 'Geometry1.Path');
		const refused = { path: undefined, codes: ['unsupported-image-clipping'] };
		const open = section('Geometry', line(1, 1, 0) + line(2, 1, 1) + line(3, 0, 1));
		expect(clip(named + open)).toEqual(refused);
		const start = line(1, 0, 0, 'MoveTo');
		const unusable = start + line(2, 'Themed', 0) + line(3, 1, 1);
		expect(clip(named + section('Geometry', unusable))).toEqual(refused);
	});

	it('rounds corners, says when it cannot, and ignores an unusable Rounding', () => {
		const named = cell('ClippingPath', 'Geometry1.Path');
		const round = clip(named + cell('Rounding', 0.2) + triangle());
		expect(round.path).toMatch(/^M 0 0 L .* A 0.2 0.2 0 0 1 .* L 1 1$/);
		expect(round.codes).toEqual([]);
		const curve =
			line(1, 0, 0, 'MoveTo') + row(2, 'ArcTo', cell('X', 2) + cell('Y', 0) + cell('A', 0.2));
		expect(
			clip(named + cell('Rounding', 0.2) + section('Geometry', curve + line(3, 1, 1))).codes,
		).toEqual(['unsupported-corner-rounding']);
		expect(clip(named + cell('Rounding', 'Themed') + triangle())).toEqual({
			path: TRIANGLE,
			codes: [],
		});
	});

	it('charges its rows to the geometry budget of the document', () => {
		let rows = 0;
		const spend = () => {
			if (++rows > 2) throw new Error('budget');
		};
		const named = cell('ClippingPath', 'Geometry1.Path');
		expect(() => clip(named + triangle(), spend)).toThrow('budget');
	});

	it('scales with the page', async () => {
		const url = new URL('./__fixtures__/picture-clipping-native.vsdx', import.meta.url);
		const shapes = (await parseVsdx(new Uint8Array(readFileSync(url)))).pages[0]!.shapes;
		const picture: VisioShape = shapes.find((shape) => shape.nameU === 'open')!;
		normalizeVisioPageGeometry([picture], 0.5, () => {});
		expect(picture.pictureClip).toBe('M 0 0 L 0.6 0 L 0.3 0.45');
	});
});
