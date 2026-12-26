import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { parseVsdx, type VisioTextRun } from 'ooxml-core/visio';
import native from '../../../core/visio/__fixtures__/character-scale-native.json';
import { renderText } from './render-text';
import { measureBrowserText } from './text-layout';

const fixture = resolve(process.cwd(), '../core/visio/__fixtures__/character-scale-native.vsdx');
const shapes = (await parseVsdx(new Uint8Array(readFileSync(fixture)))).pages[0]!.shapes;
const draw = (name: string) => {
	const group = renderText(shapes.find((shape) => shape.nameU === name)!.text!, new Set());
	const rows = [...group.querySelectorAll('text')].filter((node) => node.querySelector('tspan'));
	return { group, rows };
};
const scaleOf = (node: Element) =>
	Number(/ scale\((\S+) 1\)$/.exec(node.getAttribute('transform') ?? '')?.[1] ?? 1);

it('breaks lines by the scaled width and stretches the letters, as Visio does', () => {
	for (const [name, { scale, lines }] of Object.entries(native)) {
		const { group, rows } = draw(name);
		const drawn = [...group.querySelectorAll('text > tspan')];
		expect(
			// Without the spaces that stand for the wrapped ones.
			drawn.map((row) => row.textContent!.trim()).filter(Boolean),
			name,
		).toEqual(lines);
		for (const row of rows) expect(scaleOf(row), name).toBe(scale);
	}
});

it('gives each scale of a line its own place', () => {
	const { rows } = draw('mixed');
	expect(rows.map((row) => [row.textContent, scaleOf(row)])).toEqual([
		['Red ', 0.6],
		['apples ', 1],
		['pears', 1.5],
	]);
	const left = rows.map((row) =>
		Number(/translate\((\S+) /.exec(row.getAttribute('transform')!)![1]),
	);
	const size = 10 / 72;
	expect(left[1]! - left[0]!).toBeCloseTo(4 * 0.55 * size * 0.6);
	expect(left[2]! - left[1]!).toBeCloseTo(7 * 0.55 * size);
});

it('scales the bullet, but neither letter spacing nor tab stops', () => {
	const bullet = [...draw('bullet').group.querySelectorAll('text')].find(
		(node) => node.textContent === 'No',
	)!;
	expect(scaleOf(bullet)).toBe(0.6);
	const spaced = draw('spacing').rows[0]!.querySelector('[letter-spacing]')!;
	// Drawn inside the stretched element: 2 pt after the stretching.
	expect(Number(spaced.getAttribute('letter-spacing')) * 0.7 * 72).toBeCloseTo(2);
	const run = { fontFamily: 'Arial', fontSize: 1, letterSpacing: 0.1 } as VisioTextRun;
	const width = (fontScale = 1) => measureBrowserText('abcd', { ...run, fontScale });
	expect(width(0.5) - 0.4).toBeCloseTo((width() - 0.4) / 2);
	const tabs = draw('tabs').rows.map((row) => row.getAttribute('transform')!);
	expect(Number(/translate\((\S+) /.exec(tabs[1]!)![1])).toBeCloseTo(0.5);
});
