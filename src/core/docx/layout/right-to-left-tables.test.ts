import { describe, expect, it } from 'vitest';
import {
	drawnPages,
	firstTableBox,
	layOutCase,
	pageDifferences,
	wordTableCases,
} from '../test-support/word-tables';

const casesOf = (name: string) =>
	wordTableCases(new URL(`../__fixtures__/table-right-to-left/${name}.json`, import.meta.url));
const cases = casesOf('word-tables');
const heldOut = casesOf('word-held-out');

/** Why these differ is in the README of the fixtures. */
const KNOWN_TO_DIFFER = [
	'random-01',
	'random-02',
	'random-06',
	'random-14',
	'random-16',
	'random-38',
	'held-out-22',
	'held-out-39',
	'held-out-52',
	'held-out-55',
];

describe('right-to-left tables stand where Word puts them', () => {
	const all = [
		...Object.entries(cases),
		...Object.entries(heldOut).map(
			([name, entry]) => [name.replace('h', 'held-out-'), entry] as const,
		),
	];

	it.each(all.filter(([name]) => !KNOWN_TO_DIFFER.includes(name)))('%s', async (_name, entry) => {
		const { layout } = await layOutCase(entry);
		const { texts } = entry.pages![0]!;
		const drawn = drawnPages(layout)[0]!;
		expect(
			pageDifferences(
				{ lines: [], fills: [], texts },
				{ lines: [], fills: [], texts: drawn.texts },
			),
		).toEqual([]);
	});

	it('names every case that differs', async () => {
		const differs: string[] = [];
		for (const [name, entry] of all) {
			const { layout } = await layOutCase(entry);
			const { texts } = entry.pages![0]!;
			const drawn = drawnPages(layout)[0]!;
			const found = pageDifferences(
				{ lines: [], fills: [], texts },
				{ lines: [], fills: [], texts: drawn.texts },
			);
			if (found.length) differs.push(name);
		}
		expect(differs).toEqual(KNOWN_TO_DIFFER);
	});
});

describe('the boxes of a right-to-left table', () => {
	it('lie the other way round than the cells of the file', async () => {
		const { layout, table } = await layOutCase(cases.plain!);
		const box = firstTableBox(layout);
		expect(table.rightToLeft).toBe(true);
		expect(box.mirrored).toBe(true);
		const [row] = box.rows;
		const texts = row!.cells.map((cell) => cell[0]!.lines[0]!.fragments[0]!.text);
		expect(texts).toEqual(['C1', 'B1', 'A1']);
		const starts = row!.geometry!.map(({ xPx }) => xPx);
		expect(starts).toEqual([...starts].sort((a, b) => a - b));
	});

	it('ignores the direction a table style asks for, as Word does', async () => {
		const { layout, table } = await layOutCase(cases.styled!);
		expect(table.rightToLeft).toBeUndefined();
		expect(firstTableBox(layout).mirrored).toBeUndefined();
	});
});
