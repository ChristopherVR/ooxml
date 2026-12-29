import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { layoutVisioText } from './text-block';
import native from './__fixtures__/bullet-own-character-native.json';

const url = new URL('./__fixtures__/bullet-own-character-native.vsdx', import.meta.url);
const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)));

it.each(Object.entries(native))(
	"counts the font Visio draws a bullet of the user's own in: %s",
	(name, pitch) => {
		const { text } = pages[0]!.shapes.find(({ nameU }) => nameU === name)!;
		const { lines } = layoutVisioText(text, { measure: (part) => part.length * 0.1 });
		expect(lines).toHaveLength(3);
		const height = (lines[2]!.baseline - lines[0]!.baseline) / 2 / text.runs[0]!.fontSize;
		// A pixel of the export is 0.01 of the font size, and the pitch is measured over two lines.
		expect(Math.abs(height - pitch)).toBeLessThan(0.0075);
	},
);
