import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { composeVisioTransform, readVisioTransform } from 'ooxml-core/visio/ui';
import { parseVsdx, type VisioMatrix } from 'ooxml-core/visio';
import { renderPage } from './render-svg';
import recorded from '../../../core/visio/__fixtures__/turned-text-shadow-native.json';

const file = resolve(process.cwd(), '../core/visio/__fixtures__/turned-text-shadow-native.vsdx');
const model = await parseVsdx(new Uint8Array(readFileSync(file)));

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
		const { svg } = renderPage({ ...model, pages }, pages[0]!);
		const copies = [...svg.querySelectorAll('[data-shadow] [data-cast]')];
		expect(copies).toHaveLength(narrowed ? 1 : 0);
		const [a, b] = copies.length ? toPage(copies[0]!) : [];
		if (narrowed) expect(Math.abs(Math.hypot(a!, b!) - narrowed)).toBeLessThan(0.015);
	},
);
