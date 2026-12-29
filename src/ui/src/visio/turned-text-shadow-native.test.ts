import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { composeVisioTransform, readVisioTransform } from 'ooxml-core/visio/ui';
import { parseVsdx, type VisioMatrix } from 'ooxml-core/visio';
import { withCopies } from './pdf-copies';
import { renderPage } from './render-svg';
import recorded from '../../../core/visio/__fixtures__/turned-text-shadow-native.json';
import flat from '../../../core/visio/__fixtures__/flat-text-shadow-native.json';

const read = (name: string) =>
	parseVsdx(
		new Uint8Array(
			readFileSync(
				resolve(process.cwd(), `../core/visio/__fixtures__/${name}-text-shadow-native.vsdx`),
			),
		),
	);
const model = await read('turned');
const flatModel = await read('flat');

it('keeps both the flat words and their pointer target out of the turned group plane', () => {
	const page = flatModel.pages[0]!;
	const group = page.shapes.find(({ nameU }) => nameU === 'turned group, neither, beside fill')!;
	const label = group.children.find((shape) => shape.text.plainText)!;
	const { svg, dispose } = renderPage(flatModel, page);
	try {
		const box = svg.querySelector(`[data-shape-id="${label.id}"]`)!;
		for (const selector of ['[data-text-hit]', 'text']) {
			const part = box.querySelector(selector)!;
			expect(part).not.toBeNull();
			expect(part.closest('[data-rotation3d]')).toBeNull();
		}
	} finally {
		dispose();
	}
});

function toPage(node: Element): VisioMatrix {
	const own = readVisioTransform(node.getAttribute('transform'));
	const outer = node.parentElement;
	return outer?.localName === 'g' ? composeVisioTransform(toPage(outer), own) : own;
}

it.each(Object.entries(recorded))(
	'turns the shadow of a text in 3-D with it, as Visio does: %s',
	(name, narrowed) => {
		const page = model.pages[0]!;
		const shapes = page.shapes.filter(({ nameU }) => nameU === name);
		const pages = [{ ...page, shapes }];
		const { svg } = renderPage({ ...model, pages }, pages[0]!, { static: true });
		const copies = [...svg.querySelectorAll('[data-shadow] [data-cast]')];
		expect(copies).toHaveLength(narrowed ? 1 : 0);
		if (!narrowed) return;
		// The PDF writer gets a copy of the text in place of the reference.
		const written = withCopies(svg).querySelector('[data-shadow] [id^="visio-drawn"]')!;
		// What it repeats has a matrix of its own, which the reference takes with it.
		const { parentElement: around } = written;
		for (const copy of [copies[0]!, around!]) {
			const [a, b] = toPage(copy);
			expect(Math.abs(Math.hypot(a, b) - narrowed)).toBeLessThan(0.015);
		}
	},
);

it.each(Object.entries(flat))(
	'casts the shadow of a text that stays flat as Visio does: %s',
	(name, narrowed) => {
		const page = flatModel.pages[0]!;
		const shapes = page.shapes.filter(({ nameU }) => nameU === name);
		const pages = [{ ...page, shapes }];
		const { svg } = renderPage({ ...flatModel, pages }, pages[0]!, { static: true });
		const widths = [...svg.querySelectorAll('[data-shadow] [data-flat-text]')].map((copy) => {
			const [a, b] = toPage(copy);
			return Math.hypot(a, b);
		});
		expect(widths).toHaveLength(narrowed ? 1 : 0);
		if (narrowed) expect(Math.abs(widths[0]! - narrowed)).toBeLessThan(0.02);
	},
);
