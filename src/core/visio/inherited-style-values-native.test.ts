import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import native from './__fixtures__/inherited-style-values-native.json';

const url = new URL('./__fixtures__/inherited-style-values-native.vsdx', import.meta.url);
const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)));

it.each(Object.entries(native))('reads inherited cells as Visio does: %s', (name, expected) => {
	const { style, text, geometry } = pages[0]!.shapes.find(({ nameU }) => nameU === name)!;
	const [run] = text.runs;
	expect({
		lineColor: style.lineColor,
		lineWidth: +style.lineWidth.toFixed(6),
		linePattern: style.linePattern,
		rounded: geometry[0]!.path.includes('A'),
		fill: style.fill,
		leftMargin: +text.margins.left.toFixed(6),
		verticalAlign: text.verticalAlign,
		color: run!.color,
		size: +run!.fontSize.toFixed(6),
		bold: !!run!.bold,
		align: text.paragraphs?.[0]?.horizontalAlign,
	}).toEqual(expected);
});
