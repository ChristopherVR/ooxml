import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { geometryPaths, shapeTransform } from './geometry';
import { readSheet, type Cells } from './sheet';
import { cell, row, section, xml } from './test-fixtures';

function geometry(rows: string, width = 4, height = 2) {
	const warnings: string[] = [];
	const sheet = readSheet(parseXml(xml('Shape', section('Geometry', rows))).documentElement);
	return {
		paths: geometryPaths(
			sheet,
			width,
			height,
			(code) => warnings.push(code),
			() => {},
		),
		warnings,
	};
}
describe('Visio geometry normalization', () => {
	it('normalizes relative quadratic and cubic Bezier control points', () => {
		const { paths } = geometry(
			row(1, 'RelMoveTo', cell('X', 0) + cell('Y', 0)) +
				row(2, 'RelQuadBezTo', cell('X', 0.5) + cell('Y', 0.5) + cell('A', 0.25) + cell('B', 1)) +
				row(
					3,
					'RelCubBezTo',
					cell('X', 1) +
						cell('Y', 1) +
						cell('A', 0.5) +
						cell('B', 0) +
						cell('C', 0.75) +
						cell('D', 0.5),
				),
		);
		expect(paths[0]!.path).toBe('M 0 0 Q 1 2 2 1 C 2 0 3 1 4 2');
	});
	it('converts circular arcs and zero-bow lines', () => {
		const { paths } = geometry(
			row(1, 'MoveTo', cell('X', 0) + cell('Y', 0)) +
				row(2, 'ArcTo', cell('X', 2) + cell('Y', 0) + cell('A', 1)) +
				row(3, 'ArcTo', cell('X', 3) + cell('Y', 0) + cell('A', 0)),
		);
		expect(paths[0]!.path).toBe('M 0 0 A 1 1 0 0 1 2 0 L 3 0');
	});
	it('converts ellipses into two arcs and closes them', () => {
		const { paths } = geometry(
			row(
				1,
				'Ellipse',
				cell('X', 2) + cell('Y', 1) + cell('A', 4) + cell('B', 1) + cell('C', 2) + cell('D', 2),
			),
		);
		expect(paths[0]!.path).toBe('M 4 1 A 2 1 0 0 1 0 1 A 2 1 0 0 1 4 1 Z');
	});
	it('takes the control points of an ellipse as conjugate radii when they are not at right angles', () => {
		// A circle seen in perspective. Visio's SVG export has the radii 61.1647 and 47.8248 pt and starts at
		// 106.26, 101.17 pt from the lower left corner of the shape.
		const { paths, warnings } = geometry(
			row(
				1,
				'Ellipse',
				cell('X', 1.207744073166401) +
					cell('Y', 0.5989671878319841) +
					cell('A', 1.892618623095144) +
					cell('B', 0.7107543811235173) +
					cell('C', 1.216733052477852) +
					cell('D', 1.424342263296432),
			),
		);
		const [, x, y, rx, ry, angle] = /^M (\S+) (\S+) A (\S+) (\S+) (\S+) 0 1 /
			.exec(paths[0]!.path)!
			.map(Number);
		expect(rx! * 72).toBeCloseTo(61.1647, 3);
		expect(ry! * 72).toBeCloseTo(47.8248, 3);
		expect(angle).toBeCloseTo(71.61, 1);
		expect(x! * 72).toBeCloseTo(106.26, 1);
		expect(y! * 72).toBeCloseTo(101.17, 1);
		expect(warnings).toEqual([]);
	});
	it('converts three-point elliptical arcs and collinear arcs safely', () => {
		const arc =
			row(1, 'MoveTo', cell('X', -2) + cell('Y', 0)) +
			row(
				2,
				'EllipticalArcTo',
				cell('X', 2) + cell('Y', 0) + cell('A', 0) + cell('B', 1) + cell('C', 0) + cell('D', 2),
			);
		expect(geometry(arc).paths[0]!.path).toBe('M -2 0 A 2 1 0 0 0 2 0');
	});
	it.each([
		['a negative ratio', [0, 1, -2], 'A 2 1 0 0 0 2 0'],
		['a ratio of 0', [0, 1, 0], 'L 2 0'],
		['a ratio of 0 and a far control point', [0, 2.1, 0], 'L 0 2.1 L 2 0'],
		['the control point on the end', [2, 0, 1], 'L 2 0'],
		['the control point behind the end', [3, 0, 1], 'L 3 0 L 2 0'],
	])('draws an elliptical arc with %s as Visio does', (_, [a, b, d], expected) => {
		const arc =
			row(1, 'MoveTo', cell('X', -2) + cell('Y', 0)) +
			row(
				2,
				'EllipticalArcTo',
				cell('X', 2) + cell('Y', 0) + cell('A', a!) + cell('B', b!) + cell('C', 0) + cell('D', d!),
			);
		const { paths, warnings } = geometry(arc);
		expect(paths[0]!.path).toBe(`M -2 0 ${expected}`);
		expect(warnings).toEqual([]);
	});
	it('omits an entire section rather than joining across an unsupported curve', () => {
		const result = geometry(
			row(1, 'MoveTo', cell('X', 0)) +
				row(2, 'UnknownCurve', cell('X', 1)) +
				row(3, 'LineTo', cell('X', 2)),
		);
		expect(result.paths).toEqual([]);
		expect(result.warnings).toContain('unsupported-geometry');
	});
	it('honors geometry visibility, fill and stroke switches', () => {
		expect(geometry(cell('NoShow', 1) + row(1, 'MoveTo', '')).paths).toEqual([]);
		expect(
			geometry(cell('NoFill', 1) + cell('NoLine', 1) + row(1, 'MoveTo', '')).paths[0],
		).toMatchObject({ fill: false, stroke: false });
	});
	it('normalizes transforms without NaN from hostile cached values', () => {
		const cells: Cells = new Map([
			['PinX', { value: 'Infinity' }],
			['Angle', { value: 'NaN' }],
			['FlipX', { value: '1' }],
		]);
		expect(shapeTransform(cells, 4, 2).every(Number.isFinite)).toBe(true);
	});
	it.each([
		['a cubic curve as a Bezier', '3', 1, '', 'M 0 0 C 1 1 2 1 3 0', []],
		['a quadratic curve as a Bezier', '2', 1, '', 'M 0 0 Q 1 1 1.5 1 Q 2 1 3 0', []],
		['a curve with weights as lines', '3', 2, '', undefined, ['geometry-approximation']],
		[
			'a curve between rounded corners as a Bezier',
			'3',
			1,
			cell('Rounding', 0.1),
			'M 0 0 C 1 1 2 1 3 0',
			[],
		],
	] as const)('writes %s', (_, degree, weight, rounding, expected, notes) => {
		const rows =
			row(1, 'MoveTo', cell('X', 0) + cell('Y', 0)) +
			row(
				2,
				'NURBSTo',
				cell('X', 3) +
					cell('Y', 0) +
					cell('A', degree === '2' ? 0.5 : 0) +
					cell('B', 1) +
					cell('C', 0) +
					cell('D', 1) +
					`<Cell N="E" F="NURBS(1,${degree},1,1,1,1,0,${weight},2,1,0,1)"/>`,
			);
		const warnings: string[] = [];
		const sheet = readSheet(
			parseXml(xml('Shape', rounding + section('Geometry', rows))).documentElement,
		);
		const [drawn] = geometryPaths(
			sheet,
			4,
			2,
			(code) => warnings.push(code),
			() => {},
		);
		if (expected) expect(drawn?.path).toBe(expected);
		else expect(drawn?.path).toMatch(/^M 0 0 L .* L 3 0$/);
		expect(warnings).toEqual(notes);
	});
	it('integrates literal polyline vertices and NURBS', () => {
		const poly = geometry(
			row(1, 'MoveTo', cell('X', 0) + cell('Y', 0)) +
				row(
					2,
					'PolyLineTo',
					cell('X', 4) + cell('Y', 2) + '<Cell N="A" F="POLYLINE(0,0,0.5,0.5)"/>',
				),
		);
		expect(poly.paths[0]!.path).toBe('M 0 0 L 2 1 L 4 2');
		const nurbs = geometry(
			row(1, 'MoveTo', cell('X', 0) + cell('Y', 0)) +
				row(
					2,
					'NURBSTo',
					cell('X', 2) +
						cell('Y', 0) +
						cell('A', 0) +
						cell('B', 1) +
						cell('C', 0) +
						cell('D', 1) +
						'<Cell N="E" F="NURBS(1,2,1,1,1,1,0,1)"/>',
				),
		);
		expect(nurbs.paths[0]!.path).toBe('M 0 0 Q 1 1 2 0');
		expect(nurbs.warnings).toEqual([]);
	});

	it.each([undefined, 'Width', '1e999'])(
		'does not synthesize NURBS first control from invalid predecessor %s',
		(value) => {
			const before = row(1, 'MoveTo', cell('Y', 0) + (value === undefined ? '' : cell('X', value)));
			const curve = row(
				2,
				'NURBSTo',
				cell('X', 2) +
					cell('Y', 0) +
					cell('A', 0) +
					cell('B', 1) +
					cell('C', 0) +
					cell('D', 1) +
					'<Cell N="E" F="NURBS(1,2,1,1,1,1,0,1)"/>',
			);
			expect(geometry(before + curve).paths).toEqual([]);
		},
	);
	it('bounds numeric cached tokens before number parsing', () => {
		const result = geometry(row(1, 'MoveTo', cell('X', '1'.repeat(60000) + 'x') + cell('Y', 0)));
		expect(result.paths[0]!.path).toBe('M 0 0');
		expect(result.warnings).toContain('missing-cached-value');
	});
	it('accepts the canonical schema PolylineTo row spelling', () => {
		const result = geometry(
			row(1, 'MoveTo', cell('X', 0) + cell('Y', 0)) +
				row(
					2,
					'PolylineTo',
					cell('X', 4) + cell('Y', 2) + '<Cell N="A" F="POLYLINE(0,0,0.5,0.5)"/>',
				),
		);
		expect(result.paths[0]!.path).toBe('M 0 0 L 2 1 L 4 2');
	});
});
