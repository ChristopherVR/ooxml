import { readFileSync } from 'node:fs';
import {
	designTextMeasurer,
	parseVsdx,
	visioCasedPieces,
	type VisioDocument,
	type VisioTextRun,
} from 'ooxml-core/visio';
import { placeVisioLine, runDisplaySize, visioLetterLines } from 'ooxml-core/visio/ui';
import { beforeAll, expect, it } from 'vitest';
import recorded from '../../../core/visio/__fixtures__/text-decorations-native.json';
import { layoutParagraphs } from './paragraph-layout';

/** Arial's Hebrew letters; an ideograph is as wide as it is high. */
const OTHERS: Record<string, number> = {
	'\u05e9': 1422 / 2048,
	'\u05dc': 948 / 2048,
	'\u05d5': 505 / 2048,
	'\u05dd': 1226 / 2048,
	'\u6f22': 1,
	'\u5b57': 1,
};
const measure = (text: string, run: VisioTextRun): number => {
	const { position: _, textCase: __, ...plain } = run;
	const size = runDisplaySize(run);
	return visioCasedPieces(text, run).reduce(
		(sum, piece) =>
			sum +
			Array.from(piece.text).reduce((width, char) => {
				const style = { ...plain, fontSize: size * piece.scale };
				const own = OTHERS[char];
				return width + (own ? own * size : designTextMeasurer.width(char, style)!);
			}, 0),
		0,
	);
};

type Box = number[];
/** Lines from left to right, a line that goes on in the next box joined with it, in points. */
function joined(boxes: readonly Box[]): Box[] {
	const near = (a: number, b: number) => Math.abs(a - b) < 0.12;
	const result: Box[] = [];
	for (const [x, y, width, height] of [...boxes].sort((a, b) => a[0]! - b[0]!) as [
		number,
		number,
		number,
		number,
	][]) {
		if (result.some((box) => box.every((value, at) => near(value, [x, y, width, height][at]!))))
			continue;
		const last = result.find(
			(box) => near(box[1]!, y) && near(box[3]!, height) && near(box[0]! + box[2]!, x),
		);
		if (last) last[2] = x + width - last[0]!;
		else result.push([x, y, width, height]);
	}
	return result.sort((a, b) => (near(a[1]!, b[1]!) ? a[0]! - b[0]! : a[1]! - b[1]!));
}

let drawing: VisioDocument;
beforeAll(async () => {
	const file = '../../../core/visio/__fixtures__/text-decorations-native.vsdx';
	drawing = await parseVsdx(new Uint8Array(readFileSync(new URL(file, import.meta.url))));
});

it.each(Object.entries(recorded).map(([name, boxes], page) => ({ name, boxes, page })))(
	'draws the lines at the letters where Visio does: $name',
	({ boxes, page }) => {
		const { text } = drawing.pages[page]!.shapes[0]!;
		const { lines, top } = layoutParagraphs(text, measure);
		const drawn = lines.flatMap((line) =>
			visioLetterLines(
				placeVisioLine({ ...line, room: line.availableWidth }, measure),
				measure,
				line.align === 'left' && line.direction === 'ltr' ? line.x + line.width : undefined,
			).map((box) => [box.x, top + line.y + box.y, box.width, box.height].map((at) => at * 72)),
		);
		const [ours, visio] = [joined(drawn), joined(boxes)];
		expect(ours).toHaveLength(visio.length);
		for (const [index, box] of ours.entries())
			for (const [at, value] of box.entries())
				expect(Math.abs(value - visio[index]![at]!), JSON.stringify([ours, visio])).toBeLessThan(
					0.15,
				);
	},
);
