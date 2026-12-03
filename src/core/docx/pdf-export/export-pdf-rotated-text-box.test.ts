// @vitest-environment node
import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { textBoxLayoutFixture } from '../test-support/text-box-layout-fixture';
import { exportDocxPdf } from './index';
import { referenceFonts } from './__fixtures__/word-reference/reference';

/** The decoded content streams of a PDF (fonts and images left out). */
function content(bytes: Uint8Array): string {
	const raw = Buffer.from(bytes).toString('latin1');
	const streams: string[] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		if (/\/Filter \/FlateDecode/.test(match[1]!) && !/\/Subtype|\/Length1/.test(match[1]!))
			streams.push(inflateSync(bytes.subarray(start, start + length)).toString('latin1'));
	}
	return streams.join('\n');
}

it('clips hanging text at the shape outline and keeps the text inset for layout', async () => {
	const { model } = await loadDocx(
		await textBoxLayoutFixture([
			{
				id: 1,
				name: 'Hanging text',
				x: 1.5,
				y: 2,
				width: 2,
				height: 0.84,
				bodyPr: { lIns: '182880' },
				content: '<w:p><w:pPr><w:ind w:hanging="100"/></w:pPr><w:r><w:t>Hanging</w:t></w:r></w:p>',
			},
		]),
	);
	const { bytes } = await exportDocxPdf(model, { fonts: referenceFonts() });
	const ops = content(bytes);
	const clip = /(-?[\d.]+) [-\d.]+ ([\d.]+) [\d.]+ re\nW n\n1 0 0 1 ([\d.]+) /.exec(ops);
	expect(clip).not.toBeNull();
	// Word 16 clips this outline at x = 108.38 pt and wraps from the 0.2 inch text inset.
	expect(Number(clip?.[1]) * 0.75).toBeCloseTo(108.38, 1);
	expect(Number(clip?.[2]) * 0.75).toBeCloseTo(143.3, 0);
	expect((Number(clip?.[3]) - Number(clip?.[1])) * 0.75).toBeCloseTo(14.4, 5);
});

/** Where a text object starts (pt, y down), its direction, and whether it is a run of one glyph. */
interface Origin {
	x: number;
	y: number;
	dx: number;
	dy: number;
	repeated: boolean;
}

type Matrix = [number, number, number, number, number, number];
/** `a` applied first, then `b` (PDF `cm`: the new matrix acts in the current space). */
const times = (a: Matrix, b: Matrix): Matrix => [
	a[0] * b[0] + a[1] * b[2],
	a[0] * b[1] + a[1] * b[3],
	a[2] * b[0] + a[3] * b[2],
	a[2] * b[1] + a[3] * b[3],
	a[4] * b[0] + a[5] * b[2] + b[4],
	a[4] * b[1] + a[5] * b[3] + b[5],
];

/**
 * Where each text object of the page starts, in points on the page (y down): the text matrix
 * carried through every `cm` of the enclosing `q` blocks.
 */
function textOrigins(ops: string, pageHeight: number): Origin[] {
	const stack: Matrix[] = [];
	let ctm: Matrix = [1, 0, 0, 1, 0, 0];
	const found: Origin[] = [];
	for (const line of ops.split('\n')) {
		if (line === 'q') stack.push(ctm);
		else if (line === 'Q') ctm = stack.pop() ?? ctm;
		else if (line.endsWith(' cm')) {
			const m = line.slice(0, -3).split(' ').map(Number) as Matrix;
			ctm = times(m, ctm);
		} else {
			const tm = /\/\w+ [\d.]+ Tf 1 0 0 -1 (-?[\d.]+) (-?[\d.]+) Tm.*\[([^\]]*)\] TJ/.exec(line);
			// The body paragraph mark is outside the text box's clipped graphics state.
			if (!tm || !stack.length) continue;
			const [a, b, , , e, f] = times([1, 0, 0, 1, Number(tm[1]), Number(tm[2])], ctm);
			const glyphs = (tm[3]!.match(/<([0-9a-f]+)>/g) ?? []).join('').match(/[0-9a-f]{4}/g) ?? [];
			// PDF user space is y up; the page is read from the top, as Word's positions are.
			found.push({
				x: e,
				y: pageHeight - f,
				dx: a / Math.hypot(a, b),
				dy: -b / Math.hypot(a, b),
				repeated: glyphs.length > 20 && new Set(glyphs).size === 1,
			});
		}
	}
	return found;
}

/** The PDF of a fixture: its content operators, the page height and where each text starts. */
async function exported(name: string) {
	const docx = readFileSync(
		new URL(`./__fixtures__/rotated-text-box/${name}.docx`, import.meta.url),
	);
	const { model } = await loadDocx(new Uint8Array(docx));
	const { bytes } = await exportDocxPdf(model, {
		fonts: referenceFonts(),
		now: new Date('2026-11-29T00:00:00Z'),
	});
	const height = Number(
		/\/MediaBox \[0 0 [\d.]+ ([\d.]+)\]/.exec(Buffer.from(bytes).toString('latin1'))![1],
	);
	const ops = content(bytes);
	return { ops, texts: textOrigins(ops, height) };
}

/** How far (pt) along its line the first dot leader starts from the line's first text object. */
async function leaderStart(name: string): Promise<number> {
	const { texts } = await exported(name);
	// The leader is the text object of one repeated glyph (the full stop).
	const leader = texts.find((t) => t.repeated)!;
	const from = texts[0]!;
	return (leader.x - from.x) * from.dx + (leader.y - from.y) * from.dy;
}

/** The start of the first word of each of a box's two lines. */
async function origins(name: string) {
	const { texts } = await exported(name);
	const first = texts[0]!;
	// A word of the first line lies on the line through the first one, along its direction.
	const onFirstLine = (t: (typeof texts)[number]) =>
		Math.abs((t.x - first.x) * first.dy - (t.y - first.y) * first.dx) < 0.5;
	return { first, line2: texts.find((t) => !onFirstLine(t))! };
}

/**
 * Word 16's Save as PDF of text boxes turned by `a:xfrm/@rot` (3200400 x 1200000 EMU, "Lorem ipsum
 * dolor" over "Second line", top-left (A) or bottom-right (B) anchored, 1 pt red outline, default
 * insets): the origin (pt) of "Lorem" and "Second". At 90, 180 and 270 degrees Word writes real
 * text; at 30 and 45 it writes outlines, whose ink matches the turned text within 0.5 pt when
 * both are rendered (and whose bounding box is in `WORD_INK`). #441.
 */
const WORD_TEXT: Record<string, [[number, number], [number, number]]> = {
	'90A': [
		[308.23, 117.86],
		[294.79, 117.86],
	],
	'90B': [
		[248.81, 270.17],
		[235.37, 303.17],
	],
	'180A': [
		[393.91, 268.73],
		[393.91, 255.29],
	],
	'180B': [
		[241.61, 209.33],
		[208.61, 195.89],
	],
	'270A': [
		[242.81, 354.53],
		[256.25, 354.53],
	],
	'270B': [
		[302.21, 202.22],
		[315.65, 169.22],
	],
};

describe('exportDocxPdf text boxes turned by the shape rotation (#441)', () => {
	// Word turns the box and its text rigidly about the box's centre.
	const word0A: [number, number][] = [
		[157.22, 203.54],
		[157.22, 216.98],
	];
	const centre = [275.55, 236.15] as const;
	const turned = (degrees: number, [x, y]: [number, number]): [number, number] => {
		const r = (degrees * Math.PI) / 180;
		const [dx, dy] = [x - centre[0], y - centre[1]];
		return [
			centre[0] + dx * Math.cos(r) - dy * Math.sin(r),
			centre[1] + dx * Math.sin(r) + dy * Math.cos(r),
		];
	};

	it.each(Object.keys(WORD_TEXT))("puts the %s box's text where Word draws it", async (name) => {
		const { first, line2 } = await origins(`rot${name}`);
		const [one, two] = WORD_TEXT[name]!;
		expect(Math.abs(first.x - one[0])).toBeLessThan(0.6);
		expect(Math.abs(first.y - one[1])).toBeLessThan(0.6);
		expect(Math.abs(line2.x - two[0])).toBeLessThan(0.6);
		expect(Math.abs(line2.y - two[1])).toBeLessThan(0.6);
	});

	it.each([30, 45])('turns the text of a %i degree box about its centre', async (degrees) => {
		const { first, line2 } = await origins(`rot${degrees}A`);
		const [one, two] = [turned(degrees, word0A[0]!), turned(degrees, word0A[1]!)];
		expect(Math.abs(first.x - one[0])).toBeLessThan(0.6);
		expect(Math.abs(first.y - one[1])).toBeLessThan(0.6);
		expect(Math.abs(line2.x - two[0])).toBeLessThan(0.6);
		expect(Math.abs(line2.y - two[1])).toBeLessThan(0.6);
		// The line runs along the turn, as in Word's outlines.
		expect(first.dx).toBeCloseTo(Math.cos((degrees * Math.PI) / 180), 3);
		expect(first.dy).toBeCloseTo(Math.sin((degrees * Math.PI) / 180), 3);
	});

	it('leaves an unrotated box as it was', async () => {
		const { first, line2 } = await origins('rot0A');
		expect(Math.abs(first.x - word0A[0]![0])).toBeLessThan(0.6);
		expect(Math.abs(first.y - word0A[0]![1])).toBeLessThan(0.6);
		expect(Math.abs(line2.y - word0A[1]![1])).toBeLessThan(0.6);
		expect(first.dx).toBeCloseTo(1, 6);
		expect(first.dy).toBeCloseTo(0, 6);
	});

	it("keeps a leader on the box's own grid, as Word does when it turns the box", async () => {
		// Word 16 draws the dots of 90 and 180 degree boxes as it does the unturned box's (40.32 pt
		// from the line's start, 57 dots of 2.76 pt, the same at all three angles within 0.03 pt).
		const starts = await Promise.all(
			['r0-o0', 'r90-o0', 'r180-o0'].map((n) => leaderStart(`leader-${n}`)),
		);
		for (const start of starts) expect(Math.abs(start - 40.32)).toBeLessThan(0.6);
		expect(Math.abs(starts[1]! - starts[0]!)).toBeLessThan(0.05);
		expect(Math.abs(starts[2]! - starts[0]!)).toBeLessThan(0.05);
	});
});
