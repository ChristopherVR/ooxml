import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseVsdx } from 'ooxml-core/visio';
import { expect, it } from 'vitest';
import native from '../../../core/visio/__fixtures__/outlines-native.json';
import { prepareVisioCharts } from './chart-painter';
import { renderPage } from './render-svg';
import { covers } from './svg-coverage.fixtures';

const file = resolve(process.cwd(), '../core/visio/__fixtures__/outlines-native.vsdx');
const drawing = await parseVsdx(new Uint8Array(readFileSync(file)));
await prepareVisioCharts(drawing);

const names = ['twice the same', 'next to it', 'spike', 'half of it', 'notch', 'slit'] as const;
it.each(names)('lets %s glow only where it is filled on one side', (name) => {
	const page = drawing.pages[0]!;
	const shape = page.shapes.find((item) => item.name === name)!;
	const { svg, dispose } = renderPage(drawing, page);
	dispose();
	const own = svg.querySelector(`[data-shape-id="${shape.id}"]`)!;
	const glows = [...own.querySelectorAll('[data-glow] path')];
	// Of nothing filled there is nothing to see.
	if (name === 'twice the same')
		return expect(glows.every((path) => path.getAttribute('stroke') === 'none')).toBe(true);
	expect(glows.some((path) => path.getAttribute('stroke') === 'none')).toBe(true);
	native.shapes[name].grid.forEach((row, down) =>
		[...row].forEach((seen, across) => {
			if (seen === '?') return;
			// Beside the place, which can be on an edge.
			const at = [-0.098 + 0.15 * across, -0.099 + 0.15 * (8 - down)] as const;
			const shown = glows.some((path) => covers(path, ...at));
			expect(shown, `${at.join(', ')} is ${seen}`).toBe(seen !== '.');
		}),
	);
});
