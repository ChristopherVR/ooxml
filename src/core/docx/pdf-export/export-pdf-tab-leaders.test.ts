// @vitest-environment node
import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { loadDocx } from '../index';
import { packProbe } from '../word-spacing-docs';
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

it.each(['default', 'center', 'right'] as const)(
	'writes one selectable space at each plain tab using %s stops',
	async (stop) => {
		const tabs =
			stop === 'default'
				? ''
				: `<w:tabs><w:tab w:val="${stop}" w:pos="2400"/><w:tab w:val="right" w:pos="6500"/></w:tabs>`;
		const { model } = await loadDocx(
			await packProbe(
				`<w:p><w:pPr>${tabs}</w:pPr><w:r><w:tab/><w:tab/><w:t>End</w:t></w:r></w:p>`,
				undefined,
				15,
				false,
			),
		);
		const { bytes } = await exportDocxPdf(model, { fonts: referenceFonts() });
		const { spans } = await (await openPdf(bytes)).page(0);
		// Word writes the first tab at the margin, then the next at the first tab's stop.
		expect(spans.slice(0, 3).map(({ text }) => text)).toEqual([' ', ' ', 'End']);
		expect(spans[0]?.x).toBeCloseTo(72.024, 4);
		expect(spans[1]?.x).toBeCloseTo(stop === 'default' ? 108.02 : 192.05, 4);
	},
);

it.each(['underscore', 'heavy'])('exports %s tab leaders as underscore text', async (leader) => {
	const { model } = await loadDocx(
		await packProbe(
			`<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="6780" w:leader="${leader}"/></w:tabs></w:pPr>
			<w:r><w:t>Signature</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>Date</w:t></w:r></w:p>`,
			undefined,
			15,
			false,
		),
	);
	const { bytes } = await exportDocxPdf(model);
	const { spans } = await (await openPdf(bytes)).page(0);
	const text = spans.map((span) => span.text).join('');
	expect(text).toMatch(/^Signature +_{20,} *Date/);
});

describe('exportDocxPdf dot tab leaders (#396)', async () => {
	const docx = readFileSync(
		new URL('./__fixtures__/tab-leaders/issue-396-tab-leader-dots.docx', import.meta.url),
	);
	const { model } = await loadDocx(new Uint8Array(docx));
	const { bytes } = await exportDocxPdf(model, {
		fonts: referenceFonts(),
		now: new Date('2026-11-28T00:00:00Z'),
	});
	const ops = content(bytes);
	// A leader is a text object of one repeated glyph (the full stop): its start (px, under the 0.75
	// scale), how many dots it has and its width at the drawn pitch.
	const leaders = [
		...ops.matchAll(/\/\w+ [\d.]+ Tf 1 0 0 -1 ([\d.]+) [\d.]+ Tm[^\n[]*\[([^\]]*)\] TJ/g),
	]
		.map(([, x, array]) => ({
			x: Number(x),
			glyphs: array!.match(/<[0-9a-f]+>/g)!.flatMap((hex) => hex.slice(1, -1).match(/.{4}/g)!),
		}))
		.filter(({ glyphs }) => glyphs.length > 20 && new Set(glyphs).size === 1)
		.map(({ x, glyphs }) => ({ x, dots: glyphs.length }));

	it("draws the dots of each leader at Word's advance, as many as fit", () => {
		// Word 16's Save as PDF of this file (rebuilt from the issue's text with 1418 twip margins,
		// so lines 1 and 2 differ from the issue's 110 dots from 212.57 pt): 109, 109, 151 and 137
		// periods of 2.76 pt, from 215.33, 215.33, 99.38 and 138.02 pt (#440).
		expect(leaders.map(({ dots }) => dots)).toEqual([109, 109, 151, 137]);
		const starts = leaders.map(({ x }) => x * 0.75);
		for (const [index, word] of [215.33, 215.33, 99.38, 138.02].entries())
			expect(Math.abs(starts[index]! - word)).toBeLessThan(0.15);
	});

	it('ends the leaders of successive lines on one grid', () => {
		// Word ends every leader at 516.23 pt, 2.76 pt apart per dot, so the dots line up.
		for (const { x, dots } of leaders)
			expect(Math.abs(x * 0.75 + dots * 2.76 - 516.23)).toBeLessThan(0.15);
	});
});

describe("exportDocxPdf dot leaders on Word's page grid (#432)", () => {
	it('writes the spaces in the gaps on both sides of a right tab leader', async () => {
		const docx = readFileSync(
			new URL('./__fixtures__/tab-leaders/issue-432-right-tab-text-after.docx', import.meta.url),
		);
		const { model } = await loadDocx(docx);
		const { bytes } = await exportDocxPdf(model, { fonts: referenceFonts() });
		const { spans } = await (await openPdf(bytes)).page(0);
		const dots = spans.findIndex(({ text }) => /^\.{20,}$/.test(text));
		expect(dots).toBeGreaterThan(0);
		expect(spans[dots - 1]?.text).toBe(' ');
		expect(spans[dots + 1]?.text).toBe(' ');
		expect(spans[dots + 2]?.text).toBe('i');
	});

	/**
	 * The dot leaders of a fixture: how many dots, and where the first starts (pt) on the page (a
	 * text box's lines are drawn in the box's space, moved by its `cm`).
	 */
	async function dotLeaders(name: string, fonts = referenceFonts()) {
		const docx = readFileSync(new URL(`./__fixtures__/tab-leaders/${name}.docx`, import.meta.url));
		const { model } = await loadDocx(new Uint8Array(docx));
		const { bytes } = await exportDocxPdf(model, {
			fonts,
			now: new Date('2026-11-28T00:00:00Z'),
		});
		const ops = content(bytes);
		const box = Number(/re\nW n\n1 0 0 1 ([\d.]+) [\d.]+ cm/.exec(ops)?.[1] ?? 0);
		return [...ops.matchAll(/\/\w+ [\d.]+ Tf 1 0 0 -1 ([\d.]+) [\d.]+ Tm[^\n[]*\[([^\]]*)\] TJ/g)]
			.map(([, x, array]) => ({
				x: (Number(x) + box) * 0.75,
				dots: array!.match(/<[0-9a-f]+>/g)!.flatMap((hex) => hex.slice(1, -1).match(/.{4}/g)!),
			}))
			.filter(({ x, dots }) => x < 400 && dots.length > 20 && new Set(dots).size === 1)
			.map(({ x, dots }) => ({ x, dots: dots.length, glyph: dots[0] }));
	}
	/** The leaders drawn with the first leader's glyph (runs of one letter are left out). */
	const periods = (leaders: Awaited<ReturnType<typeof dotLeaders>>) =>
		leaders.filter(({ glyph }) => glyph === leaders[0]?.glyph);
	const close = (actual: number[], expected: number[], tolerance = 0.15) =>
		actual.forEach((value, index) =>
			expect(Math.abs(value - expected[index]!), `line ${index + 1}`).toBeLessThan(tolerance),
		);

	// Word 16 (Calibri 11 pt, A4, 2.5 cm margins, right tab with a dot leader at the margin): every
	// dot starts at a multiple of its 2.76 pt advance from the page's left edge, and the cells that
	// lie wholly between the text before and the text after the tab are filled (1 to 30 `i` after).
	it('fills the whole cells before the text after a right tab', async () => {
		const leaders = await dotLeaders('issue-432-right-tab-text-after');
		expect(leaders.map(({ dots }) => dots)).toEqual([
			115, 114, 113, 112, 111, 110, 109, 108, 107, 106, 105, 105, 104, 103, 102, 101, 100, 99, 98,
			97, 96, 95, 94, 94, 93, 92, 91, 90, 89, 88,
		]);
		close(
			leaders.map(({ x }) => x),
			leaders.map(() => 204.29),
		);
	});

	// The same with text of growing length before the tab and a number after it.
	it('starts the dots on the grid cell after the text before the tab', async () => {
		const leaders = await dotLeaders('issue-432-right-tab-text-before');
		expect(leaders.map(({ dots }) => dots)).toEqual([
			152, 148, 145, 141, 137, 133, 130, 127, 125, 120, 115, 111, 109, 104, 101, 98, 95, 91, 88, 85,
			82, 79, 76, 73, 70, 68, 66, 62, 59, 56,
		]);
		close(
			leaders.map(({ x }) => x),
			[
				99.38, 110.42, 118.7, 129.74, 140.78, 151.82, 160.1, 168.38, 173.9, 179.42, 193.25, 204.29,
				209.81, 223.61, 231.89, 240.17, 248.45, 259.49, 267.77, 276.05, 284.33, 292.61, 300.89,
				309.17, 317.47, 322.99, 328.51, 339.55, 347.83, 356.11,
			],
		);
	});

	// The grid is the page's, not the margin's: with a 75 pt left margin the dots stay on it.
	it('keeps the grid on the page when the margins move', async () => {
		const leaders = await dotLeaders('issue-432-wide-margin');
		expect(leaders.map(({ dots }) => dots)).toEqual([
			160, 160, 160, 160, 160, 160, 151, 139, 128, 116, 105, 93,
		]);
		close(
			leaders.map(({ x }) => x),
			[77.3, 77.3, 77.3, 77.3, 77.3, 77.3, 104.9, 135.26, 162.86, 193.25, 220.85, 251.21],
		);
	});

	// Word 16 (Calibri 11 pt, A4, 2.5 cm margins, right tab with a dot leader): in a text box 2.07 pt
	// right of the margin the dots stay on the page's grid, so the lines have the counts and starts
	// of the same paragraphs in the body, shifted by the box (issue #441).
	it("keeps a text box's leaders on the page's grid", async () => {
		const leaders = periods(await dotLeaders('issue-441-text-box'));
		expect(leaders.map(({ dots }) => dots)).toEqual([57, 56, 47, 46, 36, 35]);
		close(
			leaders.map(({ x }) => x),
			[113.18, 115.94, 140.78, 143.54, 171.17, 173.93],
		);
	});

	// Word 16 (Calibri 11 pt, right tab with a dot leader) in a text box with turned text (`vert`
	// runs down the page, `vert270` up): the dots sit on the page's grid along the line, 2.76 pt
	// cells from the page's top, whatever the box's offset (offsets of 0, 1.5 and 3 pt measured).
	// The boxes here are 1.5 pt off the grid of their own frame (before the fix: 58 dots down).
	async function turnedLeader(name: string) {
		const docx = readFileSync(new URL(`./__fixtures__/tab-leaders/${name}.docx`, import.meta.url));
		const { model } = await loadDocx(new Uint8Array(docx));
		const ops = content((await exportDocxPdf(model, { fonts: referenceFonts() })).bytes);
		const top = Number(/re\nW n\n1 0 0 1 [\d.]+ ([\d.]+) cm/.exec(ops)![1]);
		const length = Number(/0 -1 1 0 0 ([\d.]+) cm/.exec(ops)?.[1] ?? 0);
		const leader = [
			...ops.matchAll(/\/\w+ [\d.]+ Tf 1 0 0 -1 ([\d.]+) [\d.]+ Tm[^\n[]*\[([^\]]*)\] TJ/g),
		]
			.map((match) => ({
				x: Number(match[1]),
				glyphs: match[2]!.match(/<[0-9a-f]+>/g)!.flatMap((hex) => hex.slice(1, -1).match(/.{4}/g)!),
			}))
			.find(({ glyphs }) => glyphs.length > 20 && new Set(glyphs).size === 1)!;
		// The first dot's page y (pt): down the line from the frame's top, or up from its end.
		return {
			count: leader.glyphs.length,
			y: (length ? top + length - leader.x : top + leader.x) * 0.75,
		};
	}

	it('keeps the leaders of downward text on the page grid from its top', async () => {
		const { count, y } = await turnedLeader('issue-441-vert-text-box');
		expect(count).toBe(57);
		expect(Math.abs(y - 160.1)).toBeLessThan(0.15);
	});

	it('keeps the leaders of upward text on the page grid from its end', async () => {
		const { count, y } = await turnedLeader('issue-441-vert270-text-box');
		expect(count).toBe(57);
		expect(Math.abs(y - 331.25)).toBeLessThan(0.15);
	});

	it('draws the same paragraphs in the body on the same grid', async () => {
		const leaders = periods(await dotLeaders('issue-441-body-control'));
		expect(leaders.map(({ dots }) => dots)).toEqual([58, 57, 48, 47, 37, 36]);
		close(
			leaders.map(({ x }) => x),
			[110.42, 113.18, 138.02, 140.78, 168.41, 171.17],
		);
	});
});

describe("exportDocxPdf dot leader spacing at Word's sizes (#440)", () => {
	/** The reference fonts with the bold face of the Calibri look-alike, whose period is wider. */
	const fonts = [
		...referenceFonts(),
		{
			family: 'Carlito',
			bold: true,
			data: new Uint8Array(
				readFileSync(
					new URL('./__fixtures__/fonts/FixtureMetricSans-Bold.subset.ttf', import.meta.url),
				),
			),
		},
	];
	async function dotLeaders(name: string) {
		const docx = readFileSync(new URL(`./__fixtures__/tab-leaders/${name}.docx`, import.meta.url));
		const { model } = await loadDocx(new Uint8Array(docx));
		const { bytes } = await exportDocxPdf(model, { fonts, now: new Date('2026-11-28T00:00:00Z') });
		return [
			...content(bytes).matchAll(
				/\/\w+ [\d.]+ Tf 1 0 0 -1 ([\d.]+) [\d.]+ Tm[^\n[]*\[([^\]]*)\] TJ/g,
			),
		]
			.map(([, x, array]) => ({
				x: Number(x) * 0.75,
				glyphs: array!.match(/<[0-9a-f]+>/g)!.flatMap((hex) => hex.slice(1, -1).match(/.{4}/g)!),
			}))
			.filter(({ glyphs }) => glyphs.length > 20 && new Set(glyphs).size === 1)
			.map(({ x, glyphs }) => ({ x, dots: glyphs.length }));
	}
	const close = (actual: number[], expected: number[]) =>
		actual.forEach((value, index) =>
			expect(Math.abs(value - expected[index]!), `line ${index + 1}`).toBeLessThan(0.1),
		);

	// Word 16 (Calibri Bold 11 pt, right tab with a dot leader at 9072 twips, 1, 5, 10, 15 and 20
	// `i` before it): periods 3.00 pt apart, the advance at the drawn 11.04 pt (24.57 units of 1/600
	// inch) rounded up, on the page's grid. At the nominal size it would be 24.48 units, 2.88 pt.
	it('spaces bold Calibri 11 pt dots 3.00 pt apart', async () => {
		const leaders = await dotLeaders('issue-440-bold-calibri-11');
		expect(leaders.map(({ dots }) => dots)).toEqual([130, 126, 121, 117, 112]);
		close(
			leaders.map(({ x }) => x),
			[105.02, 117.02, 132.02, 144.02, 159.02],
		);
	});

	it('keeps regular Calibri 11 pt dots 2.76 pt apart', async () => {
		const leaders = await dotLeaders('issue-440-regular-calibri-11-control');
		expect(leaders.map(({ dots }) => dots)).toEqual([142, 138, 133, 129, 124]);
		close(
			leaders.map(({ x }) => x),
			[104.9, 115.94, 129.74, 140.78, 154.58],
		);
	});

	// One leader after `Lorem` at each size from 8 to 24 pt in half points, regular then bold. Every
	// start is a whole number of Word's pitch from the page's edge, so the starts pin the pitch
	// (2.04 to 6.12 pt regular, 2.16 to 6.36 pt bold) as well as the first cell.
	it("draws Word's dots at every size from 8 to 24 pt", async () => {
		const leaders = await dotLeaders('issue-440-font-sizes');
		expect(leaders.map(({ dots }) => dots)).toEqual([
			202, 190, 178, 168, 159, 150, 144, 137, 130, 124, 118, 110, 106, 101, 97, 93, 90, 87, 84, 81,
			79, 76, 73, 71, 69, 66, 65, 63, 61, 60, 56, 55, 54, 190, 179, 169, 160, 152, 137, 131, 125,
			120, 115, 110, 106, 102, 98, 94, 90, 85, 82, 79, 77, 74, 72, 70, 65, 64, 62, 60, 58, 57, 55,
			54, 52, 50,
		]);
		close(
			leaders.map(({ x }) => x),
			[
				91.82, 92.9, 95.78, 96.02, 98.3, 100.34, 99.38, 100.82, 102.02, 106.1, 106.94, 107.9,
				108.02, 111.62, 111.38, 114.86, 114.26, 117.62, 116.66, 119.9, 118.58, 121.7, 124.82,
				123.02, 126.02, 129.02, 126.74, 129.62, 132.5, 129.74, 135.26, 132.02, 134.66, 92.9, 93.5,
				96.02, 95.78, 97.7, 100.82, 102.02, 102.98, 103.7, 104.18, 107.9, 108.02, 107.9, 111.38,
				110.9, 114.26, 116.66, 115.46, 118.58, 117.02, 120.02, 123.02, 120.98, 126.74, 124.22,
				126.98, 129.74, 132.5, 129.38, 132.02, 134.66, 137.3, 139.94,
			],
		);
	});
});
