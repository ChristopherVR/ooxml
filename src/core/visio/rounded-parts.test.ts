import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { geometryPaths } from './geometry';
import { readSheet } from './sheet';
import { cell, row, section, xml } from './test-fixtures';

/** The radii of the arcs in the outline Visio would round with 0.6 inches. */
function radii(rows: readonly (readonly ['M' | 'L', number, number])[]): number[] {
	const body = rows
		.map(([kind, x, y], index) =>
			row(index + 1, kind === 'M' ? 'MoveTo' : 'LineTo', cell('X', x) + cell('Y', y)),
		)
		.join('');
	const sheet = readSheet(
		parseXml(xml('Shape', cell('Rounding', 0.6) + section('Geometry', body))).documentElement!,
	);
	const [outline] = geometryPaths(
		sheet,
		4,
		4,
		() => {},
		() => {},
	);
	return [...outline!.path.matchAll(/A (\S+)/g)].map(([, radius]) => Number(radius));
}

// Measured in Visio 16.0 (build 20625).
describe('rounded outlines of several parts and of inexact points', () => {
	it('halves only the first line of the section', () => {
		const corner = (y: number) =>
			[
				['M', 0, y],
				['L', 0.6, y],
				['L', 0.6, y + 1.4],
			] as const;
		expect(radii([...corner(0), ...corner(2)])).toEqual([0.3, 0.6]);
	});
	it.each([
		[0, 4],
		[7e-7, 4],
		[1e-6, 3],
	])('rounds the closing corner over a gap of %s', (gap, corners) => {
		const outline = radii([
			['M', 0, 0],
			['L', 4, 0],
			['L', 4, 4],
			['L', 0, 4],
			['L', 0, gap],
		]);
		expect(outline).toHaveLength(corners);
	});
	it.each([2e-16, 1e-12])('leaves only the corner sharp whose point repeats within %s', (near) => {
		const outline = radii([
			['M', 0, 0],
			['L', 4, 0],
			['L', 4, near],
			['L', 4, 4],
			['L', 0, 4],
		]);
		expect(outline).toEqual([0.6]);
	});
});
