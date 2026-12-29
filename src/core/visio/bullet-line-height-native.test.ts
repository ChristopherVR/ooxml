import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { layoutVisioText } from './text-block';
import native from './__fixtures__/bullet-line-height-native.json';

const url = new URL('./__fixtures__/bullet-line-height-native.vsdx', import.meta.url);
const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)));

it.each(Object.entries(native))(
	'counts the font of a bullet in the height of its line, as Visio does: %s',
	(name, baselines) => {
		const { text } = pages[0]!.shapes.find(({ nameU }) => nameU === name)!;
		// Wide enough for four of the five letters of the first paragraph beside a bullet.
		const { lines } = layoutVisioText(text, { measure: (part) => part.length * 0.28 });
		const size = text.runs[0]!.fontSize;
		expect(lines).toHaveLength(baselines.length);
		// The letters of a font may stand a little beside its baseline, the same on every line.
		const shift = lines[0]!.baseline / size - baselines[0]!;
		expect(Math.abs(shift)).toBeLessThan(0.03);
		for (const [i, { baseline }] of lines.entries())
			expect(Math.abs(baseline / size - baselines[i]! - shift), `line ${i + 1}`).toBeLessThan(0.01);
	},
);
