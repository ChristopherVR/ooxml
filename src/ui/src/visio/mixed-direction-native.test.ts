import { readFileSync } from 'node:fs';
import { parseVsdx, type VisioDocument, type VisioTextRun } from 'ooxml-core/visio';
import { placeVisioLine } from 'ooxml-core/visio/ui';
import { beforeAll, expect, it } from 'vitest';
import recorded from '../../../core/visio/__fixtures__/mixed-direction-native.json';
import { layoutParagraphs } from './paragraph-layout';

const advances: Record<string, number> = recorded.advances;
/** The advances of Arial, in which all of it is written. */
const measure = (text: string, run: VisioTextRun): number =>
	Array.from(text).reduce((sum, char) => sum + ((advances[char] ?? 0) / 2048) * run.fontSize, 0);

let drawing: VisioDocument;
beforeAll(async () => {
	const file = '../../../core/visio/__fixtures__/mixed-direction-native.vsdx';
	drawing = await parseVsdx(new Uint8Array(readFileSync(new URL(file, import.meta.url))));
});

/**
 * Each page has one text, whose words are recorded with their left edges in points, line by line. A
 * distributed line has its letters instead, and all lines the Hebrew words whole.
 */
it.each(Object.entries(recorded.pages).map(([name, lines], page) => ({ name, lines, page })))(
	'places the words where Visio does: $name',
	({ lines, page }) => {
		const { text } = drawing.pages[page]!.shapes[0]!;
		const placed = layoutParagraphs(text, measure).lines.map((line) => {
			const words: [string, number][] = [];
			for (const part of placeVisioLine({ ...line, room: line.availableWidth }, measure)) {
				let { x } = part,
					inside = false;
				for (const char of part.runs.map((run) => run.text).join('')) {
					const space = /\s/.test(char);
					if (inside && !space && (part.rtl || line.align !== 'distributed'))
						words.at(-1)![0] += char;
					else if (!space) words.push([char, x * 72]);
					inside = !space;
					const wider = part.letterSpacing + (/[ \u00a0]/.test(char) ? part.wordSpacing : 0);
					x += measure(char, part.runs[0]!) + wider;
				}
			}
			return words.sort(([, a], [, b]) => a - b);
		});
		const near = placed.map((words, index) =>
			words.map(([word, x], at) => {
				const visio = Number(lines[index]?.[at]?.[1]);
				// The PDF Visio writes rounds its advances, which adds up along a line.
				return [word, Math.abs(x - visio) < 0.6 ? visio : x];
			}),
		);
		expect(near).toEqual(lines);
	},
);
