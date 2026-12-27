import { readFileSync } from 'node:fs';
import { beforeAll, expect, it } from 'vitest';
import { parseVsdx } from './parser';
import type { VisioDocument } from './model';
import { layoutVisioText } from './text-block';
import { designTextMeasurer, visioTextExtents } from './text-extent';
import recorded from './__fixtures__/text-lines-native.json';

let drawing: VisioDocument;
beforeAll(async () => {
	const url = new URL('./__fixtures__/text-lines-native.vsdx', import.meta.url);
	drawing = await parseVsdx(new Uint8Array(readFileSync(url)));
});

/** Each page has one text; its lines are recorded as text without spaces, start and baseline, in points. */
it.each(Object.entries(recorded).map(([name, expected], page) => ({ name, expected, page })))(
	'puts the lines where Visio does: $name',
	({ expected, page }) => {
		const { text } = drawing.pages[page]!.shapes[0]!;
		const { lines, top } = layoutVisioText(text, {
			measure: (value, run) => designTextMeasurer.width(value, run)!,
		});
		const placed = lines.map((line) => {
			const free =
				line.paragraph.horizontalAlign === 'center' ? (line.right - line.left - line.width) / 2 : 0;
			const content = line.runs.map((run) => run.text).join('');
			return [
				content.replace(/\s/g, ''),
				(line.left + free) * 72,
				(top + line.baseline) * 72,
			] as const;
		});
		const visible = placed.filter(([content]) => content);
		expect(visible.map(([content]) => content)).toEqual(expected.lines.map(([content]) => content));
		for (const [index, [, left, baseline]] of visible.entries()) {
			const [, visioLeft, visioBaseline] = expected.lines[index]!;
			// A tenth of a point: the PDF Visio writes rounds its positions by up to this much.
			expect(Math.abs(left - Number(visioLeft))).toBeLessThan(0.1);
			expect(Math.abs(baseline - Number(visioBaseline))).toBeLessThan(0.1);
		}
		expect(visioTextExtents(text).height(text.width)! * 72).toBeCloseTo(expected.height, 1);
	},
);
