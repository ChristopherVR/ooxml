import { describe, expect, it } from 'vitest';
import type { ParagraphBorders, TableBorderSide } from '../table-model';
import { eighthPoints, signedTwips, twips } from '../units';
import { groupedBorderSides, paragraphBorderJoins } from '../paragraph-border-groups';
import { paragraphBoxGroups, type ParagraphBoxInput } from './paragraph-box-groups';
import { paragraphBoxCss } from './table-render';

const line = (extra: Partial<TableBorderSide> = {}): TableBorderSide => ({
	style: 'single',
	sizeEighthPoints: eighthPoints(12),
	spacePoints: 1,
	color: '#000000',
	...extra,
});
const box = (extra: Partial<TableBorderSide> = {}): ParagraphBorders => ({
	top: line(extra),
	left: line({ ...extra, spacePoints: 4 }),
	bottom: line(extra),
	right: line({ ...extra, spacePoints: 4 }),
});
const paragraph = (
	borders: ParagraphBorders | undefined,
	more: Partial<ParagraphBoxInput> = {},
): ParagraphBoxInput => ({
	formatting: borders ? { borders } : {},
	adjacentToNext: true,
	...more,
});

describe('paragraph border groups (#703)', () => {
	it('joins neighbours with equal keys and leaves lone or unbordered paragraphs alone', () => {
		expect(paragraphBorderJoins([undefined, 'a', 'a', 'a', 'b', undefined, undefined])).toEqual([
			{ joinPrevious: false, joinNext: false },
			{ joinPrevious: false, joinNext: true },
			{ joinPrevious: true, joinNext: true },
			{ joinPrevious: true, joinNext: false },
			{ joinPrevious: false, joinNext: false },
			{ joinPrevious: false, joinNext: false },
			{ joinPrevious: false, joinNext: false },
		]);
	});

	it('drops the joined edges and draws the between line on later paragraphs', () => {
		const sides = { top: 'T', bottom: 'B', left: 'L', right: 'R' };
		expect(groupedBorderSides(sides, undefined, { joinPrevious: true, joinNext: true })).toEqual({
			left: 'L',
			right: 'R',
		});
		expect(groupedBorderSides(sides, 'X', { joinPrevious: true, joinNext: false })).toEqual({
			top: 'X',
			bottom: 'B',
			left: 'L',
			right: 'R',
		});
	});

	it('groups adjacent siblings with the same borders and edges, not across containers', () => {
		const groups = paragraphBoxGroups([
			paragraph(undefined),
			paragraph(box()),
			paragraph(box()),
			paragraph(box(), { adjacentToNext: false }),
			paragraph(box()),
			paragraph(box(), { formatting: { borders: box(), indentLeftTwips: signedTwips(720) } }),
		]);
		expect(groups.map((group) => group && [group.box.joinPrevious, group.box.joinNext])).toEqual([
			undefined,
			[false, true],
			[true, true],
			[true, false],
			undefined,
			undefined,
		]);
	});

	it('moves the collapsed gap between grouped paragraphs inside the box', () => {
		const [first, second] = paragraphBoxGroups([
			paragraph(box(), {
				formatting: {
					borders: box(),
					spacingBeforeTwips: twips(120),
					spacingAfterTwips: twips(200),
				},
			}),
			paragraph(box(), {
				formatting: {
					borders: box(),
					spacingBeforeTwips: twips(300),
					spacingAfterTwips: twips(160),
				},
			}),
		]);
		expect(first).toEqual({
			box: { joinPrevious: false, joinNext: true, insideBelowPx: 20 },
			spacing: { afterTwips: 0 },
		});
		expect(second).toEqual({
			box: { joinPrevious: true, joinNext: false },
			spacing: { beforeTwips: 0 },
		});
	});

	it('draws one shared box with the shadow on its right and bottom edges', () => {
		const borders = box({ shadow: true });
		const first = paragraphBoxCss(borders, '#D9D9D9', undefined, {
			joinPrevious: false,
			joinNext: true,
		});
		const middle = paragraphBoxCss(borders, '#D9D9D9', undefined, {
			joinPrevious: true,
			joinNext: true,
		});
		const last = paragraphBoxCss(borders, '#D9D9D9', undefined, {
			joinPrevious: true,
			joinNext: false,
		});
		expect(first).toContain('border-top:2px solid #000000');
		expect(first).toContain('border-bottom:none');
		expect(first).toContain('padding-bottom:0px');
		expect(middle).toContain('border-top:none');
		expect(middle).toContain('border-bottom:none');
		expect(middle).toContain('border-left:2px solid #000000');
		expect(middle).toContain('box-shadow:2px 0 0 0 #000000');
		expect(last).toContain('border-top:none');
		expect(last).toContain('border-bottom:2px solid #000000');
		expect(last).toContain('box-shadow:2px 0 0 0 #000000,2px 2px 0 0 #000000');
		for (const css of [first, middle, last]) expect(css).toContain('background-color:#D9D9D9');
		// A lone box casts one offset copy of itself.
		expect(paragraphBoxCss(borders, undefined)).toContain('box-shadow:2px 2px 0 0 #000000');
	});

	it('draws the between line, with its space on both sides, only inside the group', () => {
		const borders = { ...box(), between: line({ spacePoints: 3 }) };
		const first = paragraphBoxCss(borders, undefined, undefined, {
			joinPrevious: false,
			joinNext: true,
			insideBelowPx: 10,
		});
		const second = paragraphBoxCss(borders, undefined, undefined, {
			joinPrevious: true,
			joinNext: false,
		});
		expect(first).toContain('padding-bottom:14px');
		expect(second).toContain('border-top:2px solid #000000');
		expect(second).toContain('padding-top:4px');
		// Without a group the between line is never drawn.
		expect(paragraphBoxCss({ between: line() }, undefined)).toEqual([]);
	});
});
