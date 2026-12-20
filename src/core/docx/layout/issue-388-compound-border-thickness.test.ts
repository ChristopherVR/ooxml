import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { eighthPoints, loadDocx } from '../index';
import { border } from './adapt-table';
import { createFakeMeasurer, layoutDocumentModel } from './index';

async function layout(name: string) {
	const { model } = await loadDocx(
		await readFile(new URL(`./fixtures/word-layout-reports/${name}.docx`, import.meta.url)),
	);
	return layoutDocumentModel(model, createFakeMeasurer());
}

/** Bordered paragraphs of a layout, in document order. */
async function borders(name: string) {
	const result = await layout(name);
	return result.pages.flatMap((page) =>
		page.columns.flatMap((column) =>
			column.blocks.flatMap((block) =>
				block.kind === 'paragraph' && block.frame?.borders?.top && block.frame.borders.bottom
					? [block.frame.borders]
					: [],
			),
		),
	);
}

const pt = (px: number) => (px * 72) / 96;

/**
 * Word's bands (pt), read from the vector paths of its own PDF export of the fixtures, band then
 * gap, from the outer edge in (`issue-388-word-compound-bands.json`). Key: style|w:sz|w:space.
 */
const WORD = JSON.parse(
	await readFile(
		new URL('./fixtures/word-layout-reports/issue-388-word-compound-bands.json', import.meta.url),
		'utf8',
	),
) as Record<string, { seq: number[]; box: number }>;

const STYLES = [
	'double',
	'thinThickSmallGap',
	'thickThinSmallGap',
	'thinThickThinSmallGap',
	'thinThickMediumGap',
	'thickThinMediumGap',
	'thinThickThinMediumGap',
	'thinThickLargeGap',
	'thickThinLargeGap',
	'thinThickThinLargeGap',
	'triple',
];

const FILES = [
	['fit-space0', 0, [2, 4, 6, 8, 12, 18, 24]],
	['fit-space4', 4, [2, 4, 6, 8, 12, 18, 24]],
	['held-space0', 0, [3, 10, 16, 20]],
	['held-space4', 4, [3, 10, 16, 20]],
] as const;

describe('compound paragraph borders against Word (#388)', () => {
	for (const [file, space, sizes] of FILES) {
		it(`draws every band and gap at Word's width and order (${file})`, async () => {
			const all = await borders(`issue-388-word-bands-${file}`);
			expect(all).toHaveLength(STYLES.length * sizes.length);
			STYLES.forEach((style, styleIndex) => {
				sizes.forEach((sz, sizeIndex) => {
					const word = WORD[`${style}|${sz}|${space}`];
					const sides = all[styleIndex * sizes.length + sizeIndex];
					expect(word, `${style} ${sz}`).toBeDefined();
					for (const side of ['top', 'bottom'] as const) {
						const compound = (sides?.[side]?.compound ?? []).map(pt);
						expect(compound, `${style} ${sz} ${side}`).toHaveLength(word?.seq.length ?? -1);
						compound.forEach((width, index) =>
							expect(
								Math.abs(width - (word?.seq[index] ?? NaN)),
								`${style} ${sz} ${side}[${index}]`,
							).toBeLessThan(0.035),
						);
						expect(pt(sides?.[side]?.spacePx ?? NaN)).toBeCloseTo(space, 6);
					}
				});
			});
		});
	}
});

// Word 16 PDF vector widths (pt) on one-cell tables. Both the wide and narrow strokes
// of thinThickMediumGap agree on all four sides, including at half-twip boundaries.
it.each([
	[2, 0.24, 0.12],
	[3, 0.24, 0.12],
	[4, 0.48, 0.24],
	[24, 3, 1.44],
	[25, 3, 1.44],
	[26, 3.24, 1.56],
	[27, 3.24, 1.56],
	[28, 3.48, 1.68],
	[49, 6, 3],
	[51, 6.24, 3.12],
	[73, 9, 4.44],
	[75, 9.24, 4.56],
	[96, 12, 6],
])('matches compound cell borders at w:sz=%i (#388)', (size, wide, thin) => {
	const sizeEighthPoints = eighthPoints(size);
	const side = border({ style: 'thinThickMediumGap', sizeEighthPoints }, undefined);
	const row = border({ style: 'double', sizeEighthPoints }, undefined, false, true);
	const points = (px: number) => Number(pt(px).toFixed(2));
	expect(side?.compound?.map(points)).toEqual([wide, thin, thin]);
	expect(row?.compound?.map(points)).toEqual([wide, wide, wide]);
	expect(pt(row?.reservePx ?? row?.widthPx ?? NaN)).toBeCloseTo((3 * sizeEighthPoints) / 8, 6);
});

it('keeps single borders at their nominal width (#388 control)', async () => {
	const result = await layout('issue-388-single-top-borders');
	const totals = result.pages.flatMap((page) =>
		page.columns.flatMap((column) =>
			column.blocks.flatMap((block) =>
				block.kind === 'paragraph' && block.frame?.borders?.top
					? [block.frame.borders.top.widthPx * 0.75]
					: [],
			),
		),
	);
	expect(totals.slice(0, 7).every((total) => Math.abs(total - 1.5) < 0.01)).toBe(true);
	expect(totals.slice(7).every((total) => Math.abs(total - 3) < 0.01)).toBe(true);
});
