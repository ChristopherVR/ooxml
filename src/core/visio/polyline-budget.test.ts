import { describe, expect, it } from 'vitest';
import type { VisioDocument } from './model';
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
	model.diagnostics.map(({ code }) => code).filter((code) => code !== 'cached-values-only');
const read = async (shapes: string[], maxGeometryCommands?: number) =>
	parseVsdx(
		await fixture({ pages: [{ id: '0', contents: `<Shapes>${shapes.join('')}</Shapes>` }] }),
		maxGeometryCommands ? { maxGeometryCommands } : {},
	);

describe('long polylines', () => {
	it('are drawn up to 4,096 points, whatever the number of digits', async () => {
		const model = await read([shape('1', polyline(4095)), shape('2', polyline(4097))]);
		expect(commands(model)[0]).toBe(4097);
		expect(notices(model)).toEqual(['geometry-limit']);
	});
	it('are left out one by one once a drawing has too many, which still opens', async () => {
		const shapes = Array.from({ length: 4 }, (_, i) => shape(`${i + 1}`, polyline(300)));
		const model = await read([...shapes, shape('5')], 1000);
		// Half of the limit on geometry goes to them, and they take nothing from other outlines.
		expect(commands(model)).toEqual([302, 0, 0, 0, 5]);
		expect(new Set(notices(model))).toEqual(new Set(['geometry-limit']));
	});
});
