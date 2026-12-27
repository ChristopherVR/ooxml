import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { parseVsdx } from 'ooxml-core/visio';
import closedParts from '../../../core/visio/__fixtures__/fill-closed-parts-native.json';
import gaps from '../../../core/visio/__fixtures__/fill-gaps-native.json';
import { renderPage } from './render-svg';
import { covers } from './svg-coverage.fixtures';

/** The grid that the evidence was read on, as shares of the box from the lower left. */
const ACROSS = [0.12, 0.33, 0.52, 0.74, 0.9];
const DOWN = [0.85, 0.64, 0.47, 0.24, 0.07];

const cases = {
	'fill-gaps-native': [gaps, '#ff0000'],
	'fill-closed-parts-native': [closedParts, '#9bd3f5'],
} as const;

it.each(Object.entries(cases))(
	'fills straight across a MoveTo, in shapes and in patterns, as Visio does: %s',
	async (file, [native, color]) => {
		const fixture = resolve(process.cwd(), `../core/visio/__fixtures__/${file}.vsdx`);
		const model = await parseVsdx(new Uint8Array(readFileSync(fixture)));
		const page = model.pages[0]!;
		const { svg, dispose } = renderPage(model, page);
		for (const [name, expected] of Object.entries(native)) {
			const shape = page.shapes.find((item) => item.nameU === name)!;
			const red = [...svg.querySelectorAll(`[data-shape-id="${shape.id}"] path`)].filter(
				(path) => path.getAttribute('fill') === color,
			);
			const painted = DOWN.map((v, row) =>
				ACROSS.map((u, column) => {
					if (expected[row]![column] === '?') return '?';
					return red.some((path) => covers(path, u * shape.width, v * shape.height)) ? '#' : '.';
				}).join(''),
			);
			expect(painted, name).toEqual(expected);
		}
		dispose();
	},
);
