import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { parseVsdx, type VisioMatrix, type VisioTextRun } from 'ooxml-core/visio';
import { composeVisioTransform, readVisioTransform } from 'ooxml-core/visio/ui';
import native from '../../../core/visio/__fixtures__/character-scale-native.json';
import { renderPage } from './render-svg';
import { renderText } from './render-text';
import { measureBrowserText } from './text-layout';

const fixture = resolve(process.cwd(), '../core/visio/__fixtures__/character-scale-native.vsdx');
const shapes = (await parseVsdx(new Uint8Array(readFileSync(fixture)))).pages[0]!.shapes;
const draw = (name: string) => {
	const group = renderText(shapes.find((shape) => shape.nameU === name)!.text!, new Set());
	const rows = [...group.querySelectorAll('text')].filter((node) => node.querySelector('tspan'));
	return { group, rows };
};
/** The place of a stretched text element, which is that of the group around it. */
const placeOf = (node: Element) =>
	/^translate\((\S+) \S+\) scale\((\S+) 1\)$/.exec(
		node.parentElement!.getAttribute('transform') ?? '',
	);
const scaleOf = (node: Element) => Number(placeOf(node)?.[2] ?? 1);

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
	const left = rows.map((row) => Number(placeOf(row)![1]));
	const size = 10 / 72;
	expect(left[1]! - left[0]!).toBeCloseTo(4 * 0.55 * size * 0.6);
	expect(left[2]! - left[1]!).toBeCloseTo(7 * 0.55 * size);
});

it('draws one straight underline below raised letters of another scale', () => {
	const run = { fontFamily: 'Arial', fontSize: 0.2, color: '#000000', underline: true };
	const text = structuredClone(shapes.find((shape) => shape.nameU === 'mixed')!.text!);
	text.runs = [
		{ ...text.runs[0]!, ...run, text: 'Red ', fontScale: 0.6 },
		{ ...text.runs[0]!, ...run, text: 'up', fontScale: 1.5, position: 'superscript' },
		{ ...text.runs[0]!, ...run, text: ' on', fontScale: 1 },
	];
	delete text.runs[2]!.fontScale;
	text.plainText = 'Red up on';
	text.paragraphs = [{ ...text.paragraphs![0]!, start: 0, end: text.plainText.length }];
	const group = renderText(text, new Set());
	const [line, ...others] = group.querySelectorAll('.underline');
	expect(others).toEqual([]);
	const width = text.runs.reduce((sum, each) => sum + measureBrowserText(each.text, each), 0);
	expect(Number(line!.getAttribute('width'))).toBeCloseTo(width);
	// Outside the stretched elements, and the letters have no line of their own.
	expect(line!.closest('[transform*="scale(0.6"], [transform*="scale(1.5"]')).toBeNull();
	expect(group.querySelector('[text-decoration]')).toBeNull();
});

it('draws the parts of a right-to-left paragraph in the order of Visio', () => {
	const text = structuredClone(shapes.find((shape) => shape.nameU === 'mixed')!.text!);
	const [first] = text.runs;
	const order = (...parts: [string, number?][]) => {
		text.runs = parts.map(([value, fontScale]) => {
			const { fontScale: _, ...run } = { ...first!, text: value };
			return fontScale ? { ...run, fontScale } : run;
		});
		text.plainText = parts.map(([value]) => value).join('');
		text.paragraphs = [
			{ ...text.paragraphs![0]!, start: 0, end: text.plainText.length, direction: 'rtl' },
		];
		return [...renderText(text, new Set()).querySelectorAll('text')]
			.filter((node) => node.querySelector('tspan')?.textContent)
			.map((node) => [node.textContent, node.getAttribute('direction')]);
	};
	expect(order(['xx'], ['xx yy', 1.6], ['yy a.'])).toEqual([
		['xx', 'ltr'],
		['xx yy', 'ltr'],
		['yy a.', 'ltr'],
	]);
	expect(order(['\u05e9\u05dc'], ['\u05d5 ab', 1.6])).toEqual([
		['ab', 'ltr'],
		['\u05d5 ', 'rtl'],
		['\u05e9\u05dc', 'rtl'],
	]);
});

it('repeats scaled letters and bullets for a glow in the place they are drawn', async () => {
	const model = await parseVsdx(new Uint8Array(readFileSync(fixture)));
	const page = model.pages[0]!;
	const members = page.shapes.filter(({ nameU }) => nameU === 'mixed' || nameU === 'bullet');
	const [member] = members;
	const glow = { color: '#ff0000', size: 0.1, opacity: 1 };
	page.shapes = [
		{
			...member!,
			id: 'group',
			kind: 'group',
			transform: [1, 0, 0, 1, 0, 0],
			geometry: [],
			text: { ...member!.text, plainText: '', runs: [], paragraphs: [] },
			style: { ...member!.style, glow },
			children: members,
		},
	];
	const { svg } = renderPage(model, page);
	/** The transforms from `top` down to a node, its own last. */
	const placed = (node: Element, top: Element): VisioMatrix =>
		node === top
			? [1, 0, 0, 1, 0, 0]
			: composeVisioTransform(
					placed(node.parentElement!, top),
					readVisioTransform(node.getAttribute('transform')),
				);
	const halo = svg.querySelector('[data-glow]')!;
	const group = halo.parentElement!;
	const letters = [...group.querySelectorAll('text')].filter((node) => node.textContent);
	const copies = [...halo.querySelectorAll('use')].filter((use) =>
		letters.includes(svg.querySelector<SVGTextElement>(use.getAttribute('href')!)!),
	);
	expect(copies).toHaveLength(letters.length);
	for (const use of copies) {
		const node = svg.querySelector(use.getAttribute('href')!)!;
		// A reference repeats the element with its own transform, below that of the reference.
		const own = readVisioTransform(node.getAttribute('transform'));
		for (const [index, value] of composeVisioTransform(placed(use, group), own).entries())
			expect(value, node.textContent!).toBeCloseTo(placed(node, group)[index]!);
	}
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
	expect(Number(placeOf(draw('tabs').rows[1]!)![1])).toBeCloseTo(0.5);
});
