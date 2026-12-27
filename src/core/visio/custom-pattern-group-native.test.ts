import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import type { VisioShape } from './model';
import { parseVsdx } from './parser';
import native from './__fixtures__/custom-pattern-group-native.json';

/** The colours of a shape's line and of everything its patterns paint. */
function colors({ geometry, style }: VisioShape): string[] {
	const used = new Set<string>();
	for (const { pattern, stroke } of geometry) {
		if (stroke && style.linePattern && !pattern?.line) used.add(style.lineColor);
		for (const paint of [pattern?.fill, pattern?.line, pattern?.over].flatMap((all) => all ?? [])) {
			if (paint.style.fill !== 'none') used.add(paint.style.fill);
			if (paint.style.linePattern) used.add(paint.style.lineColor);
		}
	}
	return [...used].sort();
}

it('leaves out the geometry of a group in a pattern, as Visio does', async () => {
	const url = new URL('./__fixtures__/custom-pattern-group-native.vsdx', import.meta.url);
	const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)));
	for (const [name, expected] of Object.entries(native))
		expect(colors(pages[0]!.shapes.find((shape) => shape.nameU === name)!), name).toEqual(expected);
});
