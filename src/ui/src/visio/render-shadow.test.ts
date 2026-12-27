import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { parseVsdx, type VisioDocument, type VisioShape } from 'ooxml-core/visio';
import { convertSvgPage } from 'ooxml-core/pdf/write';
import { exportPageSvg } from './export-svg';
import { renderPage } from './render-svg';
import recorded from '../../../core/visio/__fixtures__/fills-shadows-native.json';

const file = resolve(process.cwd(), '../core/visio/__fixtures__/fills-shadows-native.vsdx');
const source = await parseVsdx(new Uint8Array(readFileSync(file)));

afterEach(() => document.body.replaceChildren());

/** The fixture reduced to one recorded case, and the shape that shows it. */
function only(name: string): { model: VisioDocument; shape: VisioShape } {
	const entry = recorded.cases.find((candidate) => candidate.name === name)!;
	const index = recorded.cases.filter((other) => other.page === entry.page).indexOf(entry);
	const model = structuredClone(source);
	const page = model.pages.find((candidate) => candidate.name === entry.page)!;
	const shape = page.shapes[(entry.page === 'gradient' ? 3 : 2) + index]!;
	page.shapes = [shape];
	model.pages = [page];
	return { model, shape };
}
function draw(name: string, change?: (shape: VisioShape) => void) {
	const { model, shape } = only(name);
	change?.(shape);
	const { svg, warnings } = renderPage(model, model.pages[0]!);
	return { svg, warnings, shadows: [...svg.querySelectorAll<SVGGElement>('[data-shadow]')] };
}
const paints = (shadow: Element) =>
	[...shadow.querySelectorAll('path')].map((path) => [
		path.getAttribute('fill'),
		path.getAttribute('stroke'),
		path.getAttribute('opacity'),
	]);

describe('the shadow of a shape', () => {
	it.each([
		['fill 0% line 1 shadow 0%', [['#ff0000', '#ff0000', null]]],
		[
			'fill 50% line 1 shadow 0%',
			[
				['#ff0000', 'none', '0.5'],
				['none', '#ff0000', null],
			],
		],
		['fill 50% line 0 shadow 0%', [['#ff0000', 'none', '0.5']]],
		['fill 100% line 1 shadow 0%', [['none', '#ff0000', null]]],
		['fill none line 1 shadow 0%', [['none', '#ff0000', null]]],
		// Visio 16 paints the full, unblurred shadow of a line that is entirely clear.
		['line clear 50%', [['none', '#ff0000', '0.5']]],
		['line clear 100%', [['none', '#ff0000', null]]],
		['line clear 100% fill 50% blur 0 pt', [['#ff0000', 'none', '0.5']]],
		['line clear 100% fill 0% blur 4 pt', [['#ff0000', 'none', null]]],
	])('%s', (name, expected) => {
		expect(draw(name).shadows.map(paints)).toEqual([expected]);
	});
	it.each([
		'fill 100% line 0 shadow 0%',
		'fill none line 0 shadow 0%',
		'line clear 100% fill 100% blur 0 pt',
		'line clear 100% fill none blur 4 pt',
	])('%s: none', (name) => {
		expect(draw(name).shadows).toEqual([]);
	});
	it('fades with the stops of a gradient', () => {
		const { svg, shadows } = draw('gradient to clear');
		const id = /url\(#(.+)\)/.exec(shadows[0]!.querySelector('path')!.getAttribute('fill')!)![1]!;
		const stops = [...svg.querySelectorAll(`[id="${id}"] stop`)];
		expect(new Set(stops.map((stop) => stop.getAttribute('stop-color')))).toEqual(
			new Set(['#ff0000']),
		);
		expect(Number(stops.at(-1)!.getAttribute('stop-opacity'))).toBe(0);
	});
});

describe('the shadow of a group', () => {
	const name = (show: number, member = 1, memberShow = 0) =>
		`nested 0 group shadow 1 show ${show} member shadow ${member} show ${memberShow}`;
	it('is that of its own geometry with ShapeShdwShow 0', () => {
		const { shadows } = draw(name(0));
		// Its own, and the one its member casts by itself.
		expect(shadows).toHaveLength(2);
		expect(shadows[0]!.querySelectorAll('path')).toHaveLength(1);
	});
	it.each([1, 2])('holds its members and their shadows with ShapeShdwShow %i', (show) => {
		const { svg, shadows } = draw(name(show));
		const whole = shadows[0]!;
		// It lies under everything the group draws.
		expect(whole.previousElementSibling?.localName).toBe('title');
		expect(whole.querySelectorAll('[data-shadow]')).toHaveLength(1);
		expect(new Set(paints(whole).map(([fill]) => fill))).toEqual(new Set(['#ff0000']));
		expect(whole.querySelectorAll('path')).toHaveLength(3);
		// The member's own shadow stays in its own colour.
		expect(svg.innerHTML).toContain('#00a000');
	});
	it('reaches past its own box when blurred', () => {
		const { svg } = draw(name(2, 0), (group) => {
			group.style.shadow!.blur = 0.05;
			for (const child of group.children) {
				const [a, b, c, d, x, y] = child.transform;
				child.transform = [a, b, c, d, x + 5, y];
			}
		});
		const filter = svg.querySelector('filter')!;
		const right = Number(filter.getAttribute('x')) + Number(filter.getAttribute('width'));
		expect(right).toBeGreaterThan(6);
	});
	it('reaches around the shadows its members cast', () => {
		const { svg } = draw(name(2), (group) => {
			group.style.shadow = { ...group.style.shadow!, blur: 0.05 };
			const [child] = group.children;
			child!.style.shadow = { ...child!.style.shadow!, offsetX: 4, offsetY: 0, blur: 0 };
		});
		const filter = svg.querySelector('filter')!;
		const right = Number(filter.getAttribute('x')) + Number(filter.getAttribute('width'));
		expect(right).toBeGreaterThan(4);
	});
	it('turns with a member that is turned in 3-D', () => {
		const { shadows } = draw(name(2), (group) => {
			group.children[0]!.style.rotation3d = {
				x: 1,
				y: 0,
				z: 0,
				perspective: 0,
				keepTextFlat: false,
			};
		});
		const [a, b, c, d] = /matrix\((.*)\)/
			.exec(
				shadows[0]!
					.querySelector('g > g[transform^="matrix"] > path')!
					.parentElement!.getAttribute('transform')!,
			)![1]!
			.split(' ')
			.map(Number);
		expect([a, b, c, d].map((v) => Math.abs(Math.round(v! * 1000) / 1000))).toEqual([
			0.54, 0, 0, 1,
		]);
	});
	it('reaches members that a turned group draws outside their own box', () => {
		const { svg, shadows } = draw(name(2), (group) => {
			group.style.rotation3d = { x: 0.8, y: 0, z: 0, perspective: 0, keepTextFlat: false };
			group.style.shadow!.blur = 0.1;
			group.children[0]!.style.rotation3d = {
				x: 0,
				y: 0,
				z: 0,
				perspective: 0,
				distance: 20,
				keepTextFlat: false,
			};
		});
		const id = /url\(#(.+)\)/.exec(shadows[0]!.getAttribute('filter')!)![1]!;
		const filter = svg.querySelector(`#${id}`)!;
		// Lifted 20 in and turned 0.8 rad, the member moves by 20 * sin(0.8) in.
		expect(Number(filter.getAttribute('width'))).toBeGreaterThan(14.3);
	});
	it('leaves out the shadow of a member group that its layers hide', () => {
		const copies = (hidden: boolean) =>
			draw(name(2), (group) => {
				const member = group.children[0]!;
				const host = structuredClone(group);
				Object.assign(host, { id: 'host', hidden, geometry: [], children: [member] });
				const layerPrintSummary = 'unlayered' as const;
				host.visibility = { layerHidden: hidden, guide: false, noShow: false, layerPrintSummary };
				const { group: _whole, ...own } = group.style.shadow!;
				host.style.shadow = own;
				host.geometry = structuredClone(member.geometry);
				group.children = [host];
			}).shadows[0]!.querySelectorAll('[data-shadow]').length;
		expect(copies(true)).toBe(copies(false) - 1);
	});
	it('stops at a limit in nested groups that draw nothing themselves', () => {
		const started = performance.now();
		const { warnings } = draw(name(2), (group) => {
			const leaf = structuredClone(group.children[0]!);
			leaf.geometry = [];
			leaf.text.plainText = 'Leaf';
			let inner = leaf;
			for (let depth = 0; depth < 40; depth++) {
				const outer = structuredClone({ ...group, children: [] });
				Object.assign(outer, { id: String(1000 + depth), geometry: [], children: [inner] });
				inner = outer;
			}
			group.children = [inner];
		});
		expect([...warnings].join(' ')).toMatch(/shadows were omitted/);
		expect(performance.now() - started).toBeLessThan(3000);
	});
	it('stops at a limit when nested groups multiply the shadows', () => {
		const { svg, warnings } = draw(name(2), (group) => {
			let inner = structuredClone(group);
			for (let depth = 0; depth < 16; depth++) {
				const outer = structuredClone(group);
				outer.children = [inner];
				inner = outer;
			}
			group.children = [inner];
			let id = 1000;
			const renumber = (shape: VisioShape) => {
				shape.id = String(id++);
				shape.children.forEach(renumber);
			};
			renumber(group);
		});
		expect(svg.querySelectorAll('path').length).toBeLessThan(25_000);
		expect([...warnings].join(' ')).toMatch(/shadows were omitted/);
	});
});

it('writes the same shadows to a PDF page', () => {
	const convert = (name: string, change?: (shape: VisioShape) => void) => {
		const { model, shape } = only(name);
		change?.(shape);
		const out = exportPageSvg(model, 0);
		const root = new DOMParser().parseFromString(out.svg, 'image/svg+xml').documentElement;
		const result = convertSvgPage(root, out.width, out.height, new Map());
		expect(result.fallback).toEqual([]);
		return result.page!.content;
	};
	const red = /^1 0 0 rg$/m;
	expect(convert('fill 0% line 0 shadow 0%')).toMatch(red);
	expect(convert('fill 100% line 0 shadow 0%')).not.toMatch(red);
	expect(convert('Fill pattern 0 gradient 1 stops saved')).toMatch(/ sh$/m);
});
