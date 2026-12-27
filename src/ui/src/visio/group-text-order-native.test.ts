import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { parseVsdx } from 'ooxml-core/visio';
import native from '../../../core/visio/__fixtures__/group-text-order-native.json';
import { renderPage } from './render-svg';

const fixture = resolve(process.cwd(), '../core/visio/__fixtures__/group-text-order-native.vsdx');

it("paints a group's text in front of its members unless DisplayMode puts it behind", async () => {
	const model = await parseVsdx(new Uint8Array(readFileSync(fixture)));
	const page = model.pages[0]!;
	const { svg, dispose } = renderPage(model, page);
	for (const [name, displayMode] of Object.entries(native)) {
		const { id } = page.shapes.find((shape) => shape.nameU === name)!;
		const parts = [...svg.querySelector(`[data-shape-id="${id}"]`)!.children];
		const text = parts.findIndex((part) => part.textContent === name && part.tagName !== 'title');
		const member = parts.findIndex((part) => part.hasAttribute('data-shape-id'));
		expect(text, name).toBeGreaterThanOrEqual(0);
		// Visio: 2 draws the group's own text in front, 1 behind.
		expect(text > member, name).toBe(displayMode === 2);
	}
	dispose();
});
