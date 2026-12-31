import { describe, expect, it } from 'vitest';
import { contrastRatio } from '../../../color/contrast';
import { OUTLINE_THEMES } from '../../../automation/outline-slide';
import { hasDirectSubstitution } from '../../../text/font-substitution';
import { designColor } from './chart';
import { ink } from './deck-decor';
import type { DecorShape, Frame } from './deck-design-types';
import { DECK_DESIGNS } from './deck-designs';
import { tableHeading } from './table';

const ACCENTS = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'] as const;

/** Whether a shape leaves a frame free. A quarter disc in the lower right only fills its corner. */
function isClear(shape: DecorShape, frame: Frame): boolean {
	const right = frame.x + frame.width;
	const bottom = frame.y + frame.height;
	const size = shape.width;
	if (shape.path?.startsWith(`M ${size} 0 L ${size} ${size} `))
		return Math.hypot(shape.x + size - right, shape.y + size - bottom) >= size;
	return (
		shape.x >= right ||
		shape.y >= bottom ||
		shape.x + shape.width <= frame.x ||
		shape.y + shape.height <= frame.y
	);
}

it('has a design for every theme an outline can name', () => {
	expect(Object.keys(DECK_DESIGNS)).toEqual([...OUTLINE_THEMES]);
});

describe.each(Object.entries(DECK_DESIGNS))('%s', (_, design) => {
	const ratio = (a: Parameters<typeof designColor>[1], b: Parameters<typeof designColor>[1]) =>
		contrastRatio(designColor(design, a), designColor(design, b));

	it('keeps text at 4.5:1 or more on the slide and on its panels', () => {
		for (const surface of [ink('bg1'), ink('bg2')]) {
			expect(ratio(ink('tx1'), surface)).toBeGreaterThanOrEqual(7);
			expect(ratio(design.muted, surface)).toBeGreaterThanOrEqual(4.5);
			for (const accent of ACCENTS)
				expect(ratio(ink(accent), surface), accent).toBeGreaterThanOrEqual(4.5);
		}
		const heading = tableHeading(design);
		expect(ratio(heading.text, heading.fill ?? ink('bg1'))).toBeGreaterThanOrEqual(4.5);
	});

	it('keeps chart marks at 3:1 or more', () => {
		expect(ratio(design.quiet, ink('bg1'))).toBeGreaterThanOrEqual(3);
	});

	it.each(['cover', 'section', 'closing'] as const)('keeps the text of its %s readable', (name) => {
		const { background, text, muted, title, detail, decor } = design[name];
		expect(ratio(text, background)).toBeGreaterThanOrEqual(4.5);
		expect(ratio(muted, background)).toBeGreaterThanOrEqual(4.5);
		// Nothing is drawn where the title and the lines under it go.
		for (const shape of decor)
			for (const frame of [title, detail]) expect(isClear(shape, frame)).toBe(true);
	});

	it('uses fonts the viewer has a stand-in for', () => {
		for (const font of Object.values(design.fonts)) expect(hasDirectSubstitution(font!)).toBe(true);
	});
});

it('keeps the byline readable on the hills it crosses', () => {
	const { forest } = DECK_DESIGNS;
	for (const hill of [ink('accent1'), ink('tx2', { lumMod: 0.75 })])
		expect(
			contrastRatio(designColor(forest, forest.cover.muted), designColor(forest, hill)),
		).toBeGreaterThanOrEqual(4.5);
});
