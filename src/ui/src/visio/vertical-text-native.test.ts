import { readFileSync } from 'node:fs';
import {
	designTextMeasurer,
	parseVsdx,
	visioTextExtents,
	type VisioDocument,
	type VisioTextRun,
} from 'ooxml-core/visio';
import {
	copySnapshotScene,
	placeVisioLine,
	runDisplaySize,
	visioLetterLines,
	visioVerticalLetters,
	visioVerticalMeasure,
} from 'ooxml-core/visio/ui';
import { beforeAll, expect, it } from 'vitest';
import recorded from '../../../core/visio/__fixtures__/vertical-text-native.json';
import { layoutParagraphs } from './paragraph-layout';
import { renderPage } from './render-svg';
import { rowPlace } from './text-place.fixtures';

type Letter = [letter: string, x: number, y: number];
type Line = [x: number, y: number, length: number];
const pages = Object.entries(
	recorded as unknown as Record<string, { letters: Letter[]; lines?: Line[]; words?: number[][] }>,
).map(([name, { letters, lines = [], words }], page) => ({ name, letters, lines, words, page }));

let drawing: VisioDocument;
beforeAll(async () => {
	const file = '../../../core/visio/__fixtures__/vertical-text-native.vsdx';
	// Printing and exports draw a copy of the scene.
	drawing = copySnapshotScene(
		await parseVsdx(new Uint8Array(readFileSync(new URL(file, import.meta.url)))),
	);
});

const HEBREW: Record<string, number> = { ש: 1422, ל: 948, ו: 505, ם: 1226 };
/** Arial's advances; the letters of MS Gothic are half as wide as its other characters. */
const measure = visioVerticalMeasure((text, run) => {
	const { position: _, letterSpacing = 0, fontScale = 1, ...plain } = run;
	const size = runDisplaySize(run);
	return Array.from(text).reduce((sum, char) => {
		const own =
			run.fontFamily === 'MS Gothic'
				? /[ -~\uff61-\uff9f]/.test(char)
					? 1024
					: 2048
				: HEBREW[char];
		const width = own
			? (own / 2048) * size
			: designTextMeasurer.width(char, { ...plain, fontFamily: 'Arial', fontSize: size })!;
		return sum + width * fontScale + letterSpacing;
	}, 0);
});

/** Lines from right to left, one that is drawn in pieces as a whole. */
function joined(lines: readonly Line[]): Line[] {
	const whole: Line[] = [];
	for (const [x, y, length] of [...lines].sort((a, b) => a[1] - b[1])) {
		const before = whole.find(
			(line) => Math.abs(line[0] - x) < 0.12 && Math.abs(line[1] + line[2] - y) < 0.15,
		);
		if (before) before[2] += length;
		else whole.push([x, y, length]);
	}
	return whole.sort((a, b) => b[0] - a[0] || a[1] - b[1]);
}

const flat = pages.filter(({ name }) => !/scale|turned|flipped|not vertical/.test(name));
it.each(flat)('stands and turns letters where Visio does: $name', ({ page, letters, lines }) => {
	const { text } = drawing.pages[page]!.shapes[0]!;
	const layout = layoutParagraphs(text, measure);
	const placed: Letter[] = [];
	const drawn: Line[] = [];
	for (const line of layout.lines) {
		const middle = layout.top + line.top + line.height / 2;
		const parts = placeVisioLine({ ...line, room: line.availableWidth }, measure);
		const edge = line.align === 'left' ? line.x + line.width : Infinity;
		const at = (x: number, y: number): [number, number] => [(text.width - middle - y) * 72, x * 72];
		for (const { x, y, width, height } of visioLetterLines(parts, measure, edge, true)) {
			const [left, top] = at(x, y + height / 2);
			drawn.push([left, top, width * 72]);
		}
		for (const part of parts)
			for (const piece of visioVerticalLetters(part, measure)) {
				let along = part.rtl ? part.x + part.width : piece.x;
				for (const letter of piece.text) {
					const width = measure(letter, piece.run as VisioTextRun) + part.letterSpacing;
					if (part.rtl) along -= width;
					if (letter.trim()) placed.push([letter, ...at(along + piece.baseline, piece.y)]);
					if (!part.rtl) along += width + (letter === ' ' ? part.wordSpacing : 0);
				}
			}
	}
	// The Latin letters of Malgun Gothic are not measured here. An arrow is written in the export as an
	// upright glyph and here as its turned vertical form, which look the same.
	const known = ([letter]: Letter) =>
		letter !== '\u2192' && !(text.fontFamily === 'Malgun Gothic' && /[a-z]/.test(letter));
	const near = (own: readonly number[], visio: readonly number[], by: number) =>
		own.map((value, index) => (Math.abs(value - visio[index]!) < by ? visio[index]! : value));
	const order = (a: Letter, b: Letter) => b[1] - a[1] || a[2] - b[2] || (a[0] < b[0] ? -1 : 1);
	const [ours, theirs] = [placed, letters].map((all) => all.filter(known).sort(order));
	expect(
		ours!.map(([letter, x, y], index) => [
			letter,
			...near([x, y], theirs![index]!.slice(1) as number[], 0.4),
		]),
	).toEqual(theirs);
	const [own, visio] = [joined(drawn), joined(lines)];
	expect(own.map((line, index) => near(line, visio[index] ?? [], 0.15))).toEqual(visio);
});

it('takes the character scale along the line', () => {
	// Visio writes these letters as outlines: where those of `ab` and of the ideographs start and end.
	const { page, name } = pages.find((entry) => entry.name === 'character scale')!;
	const { outlines } = recorded[name as 'character scale'];
	const [line] = layoutParagraphs(drawing.pages[page]!.shapes[0]!.text, measure).lines;
	const [part] = placeVisioLine({ ...line!, room: line!.availableWidth }, measure);
	const letters = visioVerticalLetters(part!, measure);
	expect(letters.map(({ text }) => text)).toEqual(['ab ', '\u65e5\u672c\u8a9e']);
	const [latin, upright] = letters.map(({ x, step, text }) => [
		x * 72,
		(x + step * text.length) * 72,
	]);
	expect(outlines[0]![0]! - latin![0]!).toBeCloseTo(0.4, 0);
	// Ideographs leave about a tenth of their cell free at both ends.
	expect(outlines[1]![0]! - upright![0]!).toBeGreaterThan(0);
	expect(outlines[1]![0]! - upright![0]!).toBeLessThan(2);
	expect(upright![1]! - outlines[1]![1]!).toBeGreaterThan(0);
	expect(upright![1]! - outlines[1]![1]!).toBeLessThan(2);
});

it('turns and moves the text with its shape, and never mirrors it', () => {
	for (const { name, page, letters, words } of pages.filter(({ name }) =>
		/turned|flip/.test(name),
	)) {
		const { svg, dispose } = renderPage(drawing, drawing.pages[page]!);
		const rows = [...svg.querySelectorAll('text > tspan')].filter((row) =>
			/^(ab|cd )/.test(row.textContent!),
		);
		dispose();
		expect(rows, name).toHaveLength(2);
		for (const [index, row] of rows.entries()) {
			const { mirrored, angle, ...start } = rowPlace(row);
			expect(mirrored, name).toBe(false);
			// The shape is an inch from the top left of the page.
			let [x, y] = [(start.x - 1) * 72, (start.y - 1) * 72];
			let visio = letters.filter(([letter]) => /[ac]/.test(letter))[index]?.slice(1) as number[];
			if (words) {
				// Visio writes turned letters as outlines: about the middle of `ab` and `cd`.
				const [cos, sin] = [Math.cos((angle * Math.PI) / 180), Math.sin((angle * Math.PI) / 180)];
				x += 9.5 * cos - 6.5 * sin;
				y -= 9.5 * sin + 6.5 * cos;
				visio = words[index]!;
			}
			expect(Math.hypot(x - visio[0]!, y - visio[1]!), name).toBeLessThan(words ? 2 : 0.3);
		}
	}
});

it('asks for the forms of upright characters, and for no others', () => {
	const named = (name: string) => drawing.pages[pages.find((page) => page.name === name)!.page]!;
	const drawn = (name: string) => {
		const { svg, dispose } = renderPage(drawing, named(name));
		const texts = [...svg.querySelectorAll('text')].map((text) => [
			text.textContent,
			text.style.fontFeatureSettings,
			text.getAttribute('data-pdf-vertical'),
			text.getAttribute('lang'),
			Math.round(rowPlace(text.querySelector('tspan')!).angle) || 0,
		]);
		dispose();
		return texts;
	};
	const ja = '\u65e5\u672c\u8a9e';
	expect(drawn('Japanese letters in Arial')).toEqual([
		[ja, '"vert"', 'true', null, 0],
		[' abc', '', null, null, -90],
	]);
	expect(drawn('Chinese punctuation')[0]!.slice(1)).toEqual(['"vert"', 'true', 'zh-Hans', 0]);
	expect(drawn('not vertical')).toEqual([[`ab ${ja[0]}`, '', null, null, 0]]);
});

it('leaves what TEXTWIDTH and TEXTHEIGHT say to the text', () => {
	const { text } = drawing.pages[0]!.shapes[0]!;
	const { vertical: _, ...horizontal } = text;
	expect(text.vertical).toBe(true);
	for (const [own, other] of [[visioTextExtents(text), visioTextExtents(horizontal)]]) {
		expect(own!.width()).toBe(other!.width());
		expect(own!.height(2)).toBe(other!.height(2));
	}
});
