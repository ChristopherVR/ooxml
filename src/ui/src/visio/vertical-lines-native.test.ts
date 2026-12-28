import { readFileSync } from 'node:fs';
import {
	designTextMeasurer,
	parseVsdx,
	type VisioDocument,
	type VisioTextRun,
} from 'ooxml-core/visio';
import {
	placeVisioLine,
	runDisplaySize,
	visioLetterLines,
	visioVerticalMeasure,
} from 'ooxml-core/visio/ui';
import { beforeAll, expect, it } from 'vitest';
import recorded from '../../../core/visio/__fixtures__/vertical-lines-native.json';
import { layoutParagraphs } from './paragraph-layout';

/** Along the line from its start, across it, the length and the thickness, in points. */
type Line = [along: number, across: number, length: number, thickness: number];

let drawing: VisioDocument;
beforeAll(async () => {
	const file = '../../../core/visio/__fixtures__/vertical-lines-native.vsdx';
	drawing = await parseVsdx(new Uint8Array(readFileSync(new URL(file, import.meta.url))));
});

/** Advances of the fonts that the measurer does not know. */
const OTHERS: Record<string, (char: string) => number> = {
	'Courier New': () => 0.6,
	Verdana: (char) => ({ c: 0.521, d: 0.623 })[char] ?? 0.352,
};
/** An ideograph is as wide as it is high. */
const horizontal = (text: string, run: VisioTextRun): number => {
	const { position: _, ...plain } = run;
	const fontSize = runDisplaySize(run);
	const own = OTHERS[run.fontFamily];
	return Array.from(text).reduce(
		(sum, char) =>
			sum +
			(own
				? own(char) * fontSize
				: (designTextMeasurer.width(char, { ...plain, fontSize }) ?? fontSize)),
		0,
	);
};
const near = (a: number, b: number) => Math.abs(a - b) < 0.12;
/** Visio draws a line in pieces, one for each run. */
function joined(lines: readonly Line[]): Line[] {
	const whole: Line[] = [];
	for (const [x, y, length, thickness] of [...lines].sort((a, b) => a[0] - b[0])) {
		const before = whole.find(
			(line) => near(line[1], y) && near(line[3], thickness) && near(line[0] + line[2], x),
		);
		if (before) before[2] = x + length - before[0];
		else whole.push([x, y, length, thickness]);
	}
	return whole.sort((a, b) => (near(a[1], b[1]) ? a[0] - b[0] : a[1] - b[1]));
}

it.each(Object.entries(recorded).map(([name, lines], page) => ({ name, lines, page })))(
	'draws lines beside mixed letters where Visio does: $name',
	({ name, lines, page }) => {
		const { text } = drawing.pages[page]!.shapes[0]!;
		expect(!!text.vertical).toBe(!name.startsWith('horizontal'));
		const measure = text.vertical ? visioVerticalMeasure(horizontal) : horizontal;
		const layout = layoutParagraphs(text, measure);
		const [line] = layout.lines;
		const parts = placeVisioLine({ ...line!, room: line!.availableWidth }, measure);
		const from = layout.top + (text.vertical ? line!.top + line!.height / 2 : line!.y);
		const ours = visioLetterLines(parts, measure, line!.x + line!.width, text.vertical).map(
			({ x, y, width, height }): Line => {
				const across = from + y + height / 2;
				const point = text.vertical ? text.width - across : across;
				return [x * 72, point * 72, width * 72, height * 72];
			},
		);
		const visio = (lines as Line[]).map(([a, b, length, thickness]): Line =>
			text.vertical ? [b, a, length, thickness] : [a, b, length, thickness],
		);
		const [drawn, wanted] = [joined(ours), joined(visio)];
		expect(drawn).toHaveLength(wanted.length);
		for (const [index, line] of drawn.entries())
			for (const [at, value] of line.entries())
				expect(Math.abs(value - wanted[index]![at]!), JSON.stringify([drawn, wanted])).toBeLessThan(
					0.1,
				);
	},
);
