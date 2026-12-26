import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import { effectBoxes } from '../test-support/effect-boxes';

const fixture = (name: string) =>
	readFileSync(fileURLToPath(new URL(`./__fixtures__/object-effects/${name}`, import.meta.url)));
const measured = JSON.parse(fixture('powerpoint.json').toString('utf8')) as {
	decks: Record<string, { slide: number; object: number; box: number[] }[]>;
};

/** Points; a pixel of the pictures the boxes were read off is a quarter of one. */
const TOLERANCE = 0.5;
/** Objects known to differ by more, with the largest difference (see the fixture's README). */
const KNOWN: Record<string, number> = {
	'shapes-groups-tables 2/4': 0.8,
	'shapes-groups-tables 6/11': 1.3,
};

describe('shadows and reflections as PowerPoint 16 places them', () => {
	it.each(Object.entries(measured.decks))('in %s.pptx', async (name, objects) => {
		const slides = await effectBoxes(new Uint8Array(fixture(`${name}.pptx`)));
		const off = objects.flatMap(({ slide, object, box }) => {
			const own = slides[slide - 1]?.[object - 1];
			const edges = own ? [own.x, own.y, own.x + own.width, own.y + own.height] : [];
			const distance = Math.max(...box.map((edge, side) => Math.abs(edge - (edges[side] ?? NaN))));
			const key = `${slide}/${object}`;
			return distance <= (KNOWN[`${name} ${key}`] ?? TOLERANCE) ? [] : [`${key}: ${distance}`];
		});
		expect(objects.length).toBeGreaterThan(5);
		expect(off).toEqual([]);
	});
});
