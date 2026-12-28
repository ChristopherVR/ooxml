import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import type { VisioShape } from './model';
import { parseVsdx } from './parser';
import native from './__fixtures__/custom-pattern-names-native.json';

/** The colours of a shape's line, of what its patterns paint, and of its members. */
function colors({ geometry, style, children }: VisioShape): string[] {
	const used = new Set<string>(children.flatMap(colors));
	for (const { pattern, stroke } of geometry) {
		if (stroke && style.linePattern && !pattern?.line) used.add(style.lineColor);
		for (const paint of [pattern?.fill, pattern?.line, pattern?.over].flatMap((all) => all ?? []))
			if (paint.style.fill !== 'none') used.add(paint.style.fill);
	}
	return [...used].sort();
}

describe('the master a custom pattern names, against Visio 16', async () => {
	const url = new URL('./__fixtures__/custom-pattern-names-native.vsdx', import.meta.url);
	const { pages, diagnostics } = await parseVsdx(new Uint8Array(readFileSync(url)));
	const find = (name: string) => pages[0]!.shapes.find((shape) => shape.nameU === name)!;

	it.each(Object.entries(native))('%s', (name, expected) => {
		expect(colors(find(name))).toEqual([...expected].sort());
	});
	it('says so only where Visio shows a solid line as well', () => {
		const missing = diagnostics.filter(({ message }) => message.includes('custom'));
		expect(missing.map(({ shapeId }) => Number(shapeId)).sort((a, b) => a - b)).toEqual(
			Object.keys(native)
				.map((name) => Number(find(name).id))
				.filter((id) => [6, 7, 8, 21, 22].includes(id)),
		);
	});
});
