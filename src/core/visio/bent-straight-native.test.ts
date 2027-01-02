import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { visioLineJumpPaths } from './line-jumps';
import type { VisioPage, VisioShape } from './model';
import { parseVsdx } from './parser';

const file = new URL('./__fixtures__/bent-straight-native.vsdx', import.meta.url);

it('keeps the bends of a straight connector, as Visio does', async () => {
	const page = (await parseVsdx(readFileSync(file))).pages[0]!;
	const drawn = visioLineJumpPaths(page);
	const path = Object.fromEntries(
		page.shapes.map((shape) => [
			shape.name,
			(drawn.get(shape)?.[0] ?? shape.geometry[0]!.path)
				.split(/ ?[ML] /)
				.slice(1)
				.map((point) => point.split(' ').map((value) => Math.round(Number(value) * 1000) / 1000)),
		]),
	);
	const at = (points: readonly (readonly [number, number])[]) =>
		points.map(([x, y]) => [expect.closeTo(x, 2), expect.closeTo(y, 2)]);
	expect(page.shapes.map(({ connectorRoute }) => connectorRoute)).toEqual(
		Array(4).fill('straight'),
	);
	// prettier-ignore
	expect(path).toEqual({
		'Straight': at([[0, 0], [2, -1]]),
		'One bend': at([[0, 0], [1.4, 0], [2, -1]]),
		'Two bends': at([[0, 0], [0.4, -1], [2, 0.1], [2, -1]]),
		'Back to the start side': at([[0.1, 0], [0.8, 0], [0.8, -1], [0.1, -1]]),
	});
});

it('puts line jumps on a bent connector and where others cross it, as Visio does', async () => {
	const bytes = readFileSync(
		new URL('./__fixtures__/bent-straight-jumps-native.vsdx', import.meta.url),
	);
	const page = (await parseVsdx(bytes)).pages[0]!;
	// Half a circle is the same arc as the large and as the small one.
	const rounded = (path: string) =>
		path
			.replace(/ 0 1 ([01]) /g, ' 0 0 $1 ')
			.replace(/-?\d+\.\d+/g, (value) => String(Math.round(Number(value) * 1000) / 1000));
	const drawn = visioLineJumpPaths(page);
	const jumping = page.shapes.filter(({ geometry }) => geometry[0]!.path.includes('A'));
	expect(jumping.map(({ name }) => name)).toEqual(['Bent', 'Level', 'Sloping']);
	// The saved jumps are those that Visio drew.
	for (const shape of jumping)
		expect(rounded(drawn.get(shape)![0]!)).toBe(rounded(shape.geometry[0]!.path));
	// Without jumps on the page, the saved ones go and the bend stays.
	const quiet = { ...page, layout: { ...page.layout, lineJumpCode: 0 } };
	const bent = page.shapes[0]!;
	expect(visioLineJumpPaths(quiet, true).get(bent)).toEqual(['M 0 0 L 3.5 0.5 L 4 5']);
});

const line = (id: string, path: string, ends: readonly number[], jumps: Partial<VisioShape>) =>
	({
		id,
		name: id,
		kind: 'connector',
		width: 4,
		height: 4,
		transform: [1, 0, 0, 1, 0, 0],
		geometry: [{ path, fill: false, stroke: true }],
		connectorRoute: 'straight',
		lineEnds: { begin: { x: ends[0]!, y: ends[1]! }, end: { x: ends[2]!, y: ends[3]! } },
		children: [],
		hidden: false,
		...jumps,
	}) as unknown as VisioShape;
const page = (shapes: VisioShape[]): VisioPage => ({
	id: '0',
	name: 'Page',
	width: 8,
	height: 6,
	isBackground: false,
	shapes,
	connectors: [],
	layout: { lineJumpCode: 1, lineJumpStyle: 1 },
});

it.each([1, 2, 3, 4, 5, 6, 7, 8, 9])('still takes back a saved jump of style %s', (style) => {
	for (const ends of [
		[1, 2, 5, 2],
		[1, 1, 5, 3],
	]) {
		const straight = `M ${ends[0]} ${ends[1]} L ${ends[2]} ${ends[3]}`;
		const other = line('2', 'M 3 0 L 3 4', [3, 0, 3, 4], {});
		const jumping = line('1', straight, ends, { lineJumpCode: 2, lineJumpStyle: style });
		const saved = visioLineJumpPaths(page([jumping, other])).get(jumping)![0]!;
		expect(saved).not.toBe(straight);
		const quiet = line('1', saved, ends, { lineJumpCode: 4 });
		expect(visioLineJumpPaths(page([quiet, other])).get(quiet)).toEqual([straight]);
	}
});

it.each([
	['ends', 'M 0 0 L 0 0.9 A 0.05 0.05 0 0 1 0 1 L 3 1'],
	['starts', 'M 0 0 L 0 1 A 0.05 0.05 0 0 1 0.1 1 L 3 1'],
])('keeps a corner of a route at which a saved jump %s', (_, saved) => {
	for (const connectorRoute of ['right-angle', 'straight'] as const) {
		const route = line('1', saved, [0, 0, 3, 1], { connectorRoute });
		const quiet = { ...page([route]), layout: { lineJumpCode: 0 } } as VisioPage;
		expect(visioLineJumpPaths(quiet, true).get(route)).toEqual(['M 0 0 L 0 1 L 3 1']);
	}
});
