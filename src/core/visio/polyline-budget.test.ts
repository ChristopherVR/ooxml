import { describe, expect, it } from 'vitest';
import type { VisioDocument } from './model';
import { parseVsdxPages } from './parse-incremental';
import { parseVsdx } from './parser';
import { cell, fixture, row, section, shape } from './test-fixtures';

/** An outline of one polyline with as many points, each written with all its digits. */
const polyline = (count: number) => {
	const points = Array.from({ length: count }, (_, i) =>
		[Math.cos(i), Math.sin(i)].map((value) => (value / 3 + 0.5).toFixed(15)).join(','),
	);
	const formula = `POLYLINE(0,0,${points.join(',')})`;
	return section(
		'Geometry',
		row(1, 'MoveTo', cell('X', 0) + cell('Y', 0)) +
			row(2, 'PolylineTo', cell('X', 1) + cell('Y', 1) + cell('A', formula)),
	);
};
const commands = (model: VisioDocument) =>
	model.pages[0]!.shapes.map((item) =>
		item.geometry.reduce((sum, { path }) => sum + path.match(/[ML]/g)!.length, 0),
	);
const notices = (model: VisioDocument) =>
	model.diagnostics.filter(({ code }) => code !== 'cached-values-only');
const codes = (model: VisioDocument) => notices(model).map(({ code }) => code);
const read = async (shapes: string[], maxGeometryCommands?: number) =>
	parseVsdx(
		await fixture({ pages: [{ id: '0', contents: `<Shapes>${shapes.join('')}</Shapes>` }] }),
		maxGeometryCommands ? { maxGeometryCommands } : {},
	);

describe('long polylines', () => {
	it('are drawn up to 4,096 points, whatever the number of digits', async () => {
		const model = await read([shape('1', polyline(4095)), shape('2', polyline(4097))]);
		expect(commands(model)[0]).toBe(4097);
		expect(codes(model)).toEqual(['geometry-limit']);
	});
	it('are left out one by one once a drawing has too many, which still opens', async () => {
		const shapes = Array.from({ length: 4 }, (_, i) => shape(`${i + 1}`, polyline(300)));
		const model = await read([...shapes, shape('5')], 1000);
		// Half of the limit on geometry goes to them, and they take nothing from other outlines.
		expect(commands(model)).toEqual([302, 0, 0, 0, 5]);
		// One notice for the drawing, however many they are.
		expect(notices(model)).toEqual([
			{
				code: 'geometry-limit',
				severity: 'warning',
				message:
					'The long polylines of this drawing exceed the safe limit. Left out, with their geometry sections: 3.',
			},
		]);
	});
	it('are no longer looked at once too much was read, unlike short ones', async () => {
		const shapes = Array.from({ length: 40 }, (_, i) => shape(`${i + 1}`, polyline(300)));
		const wrong = polyline(300).replace('POLYLINE(', 'POLYLINE(Width,');
		const model = await read([...shapes, shape('41', wrong), shape('42', polyline(200))], 1000);
		expect(commands(model).slice(-2)).toEqual([0, 202]);
		// The one that is wrong is not read, so it is only counted.
		expect(notices(model).map(({ message }) => message.match(/\d+/)?.[0])).toEqual(['40']);
	});
	it('are read again with the whole drawing after an edit of one page', async () => {
		const contents = `<Shapes>${shape('1', polyline(300))}${shape('2', polyline(300))}</Shapes>`;
		const pages = ['0', '1'].map((id) => ({ id, contents }));
		const bytes = await fixture({ pages });
		const options = { maxGeometryCommands: 1300 };
		const before = await parseVsdx(bytes, options);
		expect(codes(before)).toEqual(['geometry-limit']);
		// On its own the page would show both of its polylines.
		expect(await parseVsdxPages(bytes, before, ['1'], options)).toBeUndefined();
	});
	it('are read again with the whole drawing after the edit that makes them too many', async () => {
		const drawing = (count: number) => {
			const shapes = Array.from({ length: count }, (_, i) => shape(`${i + 1}`, polyline(300)));
			return fixture({
				pages: [
					{ id: '0', contents: `<Shapes>${shape('1', polyline(300))}</Shapes>` },
					{ id: '1', contents: `<Shapes>${shapes.join('')}</Shapes>` },
				],
			});
		};
		const options = { maxGeometryCommands: 1300 };
		const before = await parseVsdx(await drawing(0), options);
		const fits = await drawing(1);
		const merged = await parseVsdxPages(fits, before, ['1'], options);
		expect(merged).toEqual(await parseVsdx(fits, options));
		expect(codes(merged!)).toEqual([]);
		// Its two fit on their own page, but not with the one on the other page.
		const over = await drawing(2);
		expect(codes(await parseVsdx(over, { ...options, pages: ['1'] }))).toEqual([]);
		expect(await parseVsdxPages(over, before, ['1'], options)).toBeUndefined();
	});
});
