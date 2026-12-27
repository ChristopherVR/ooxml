import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { layoutVisioText } from './text-block';
import native from './__fixtures__/missing-font-position-native.json';

it('raises letters and spaces lines in a missing font as in Calibri, as Visio does', async () => {
	const url = new URL('./__fixtures__/missing-font-position-native.vsdx', import.meta.url);
	const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)));
	const text = (name: string) => pages[0]!.shapes.find((shape) => shape.nameU === name)!.text;
	/** One pixel of Visio's picture, as a share of the font size. */
	const pixel = 0.0145;
	for (const [font, { rise, lines }] of Object.entries(native)) {
		const raised = text(`${font} raised`).runs.find((run) => run.position === 'superscript')!;
		expect(Math.abs(raised.positionShift! - rise), `${font}, rise`).toBeLessThan(pixel);
		const block = layoutVisioText(text(`${font} mixed`), { measure: (value) => value.length / 10 });
		const [first, second] = block.lines;
		const distance = (second!.baseline - first!.baseline) / raised.fontSize;
		expect(Math.abs(distance - lines), `${font}, lines`).toBeLessThan(pixel);
	}
	const [missing, calibri] = ['missing', 'Calibri'].map((font) =>
		text(`${font} raised`).runs.map((run) => [run.positionSize, run.positionShift]),
	);
	expect(missing).toEqual(calibri);
});
