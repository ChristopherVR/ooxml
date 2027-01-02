import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { layoutVisioText } from './text-block';
import { designTextMeasurer } from './text-extent';
import { placeVisioLine } from './ui/line-parts';

const file = new URL('./__fixtures__/default-tabs-native.vsdx', import.meta.url);
const { pages } = await parseVsdx(readFileSync(file));

/** The lines Visio broke each text into: where its words start, in inches from the left edge. */
const VISIO: Record<string, [text: string, left: number][][]> = {
	'After several tabs': [
		[
			['Classes:', 0],
			['First', 1],
		],
		[['Secondary', 0.5]],
	],
	'Lines that start with tabs': [
		[
			['Name:', 0],
			['Alexandria', 1],
		],
		[['Alexandria', 0.5]],
		[['Alexandria', 0.5]],
	],
	'Two tabs': [[['Delivery to the office', 0]], [['Monday', 0.5]]],
	'In the right indent': [[['Delivery to office', 0]], [['Monday', 0.5]]],
	'Long word': [[['Price', 0]], [['Administrationsgebaeud', 0.5]], [['e', 0]]],
	'Room at the stop': [
		[
			['Delivery to the office', 0],
			['Monday', 1.5],
		],
	],
};

it.each(Object.entries(VISIO))('takes default tabs along as Visio does: %s', (name, expected) => {
	const { text } = pages[0]!.shapes.find((shape) => shape.name === name)!;
	const measure = (value: string, run: Parameters<typeof designTextMeasurer.width>[1]) =>
		designTextMeasurer.width(value, run)!;
	const placed = layoutVisioText(text, { measure }).lines.map(({ runs, start, end, tabs = [] }) =>
		placeVisioLine(
			{
				runs,
				align: 'left',
				direction: 'ltr',
				last: true,
				left: start,
				room: end - start,
				tabs: { stops: tabs, origin: -start, spacing: text.defaultTabStop ?? 0.5 },
			},
			measure,
		).flatMap((part) => {
			const words = part.runs
				.map((run) => run.text)
				.join('')
				.trim();
			return words ? [[words, Math.round(part.x * 100) / 100]] : [];
		}),
	);
	expect(placed).toEqual(expected);
});
