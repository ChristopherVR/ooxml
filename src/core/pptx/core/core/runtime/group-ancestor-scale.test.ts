/**
 * The helpers that carry the scale of the groups above a
 * nested group, and the placement basis of a group inside a group that has no
 * captured child space. The end-to-end cases are in
 * `__tests__/integration/nested-group-scaled-ancestor-save.test.ts`.
 */
import { describe, expect, it } from 'vitest';

import { rewrapGroupOwnBox } from './group-tight-rewrap-own-box';
import {
	ancestorScaleBelow,
	ancestorScaleOf,
	childSpaceOwnerOf,
	isGroupChildUnchanged,
	isOwnPlacementCaptured,
	NO_ANCESTOR_SCALE,
} from './group-xfrm-preservation';

const EMU = 9525;

/** A scale-0.5 card (ext 3000000x1600000 over chExt 6000000x3200000). */
const CARD = {
	chOffXEmu: 200000,
	chOffYEmu: 300000,
	chExtWidthEmu: 6000000,
	chExtHeightEmu: 3200000,
	widthEmu: 3000000,
	heightEmu: 1600000,
};

/** A scale-0.5 group inside the card (ext 800000x400000 over chExt 1600000x800000). */
const INNER = {
	chOffXEmu: 0,
	chOffYEmu: 0,
	chExtWidthEmu: 1600000,
	chExtHeightEmu: 800000,
	widthEmu: 800000,
	heightEmu: 400000,
	// Stored in the card's render frame: ((500000 - 200000) * 0.5) EMU from the card's origin, ext * 0.5.
	x: 150000 / EMU,
	y: 350000 / EMU,
	width: 400000 / EMU,
	height: 200000 / EMU,
	xEmu: 500000,
	yEmu: 1000000,
};

describe('childSpaceOwnerOf / ancestorScaleBelow', () => {
	it('returns the group itself when nothing above scales it', () => {
		expect(childSpaceOwnerOf(CARD)).toBe(CARD);
		expect(childSpaceOwnerOf(CARD, NO_ANCESTOR_SCALE)).toBe(CARD);
	});

	it('scales one axis when only that axis has a scale above', () => {
		expect(childSpaceOwnerOf(INNER, { x: 1, y: 0.5 })).toMatchObject({
			widthEmu: 800000,
			heightEmu: 200000,
		});
		expect(childSpaceOwnerOf(INNER, { x: 0.5, y: 1 })).toMatchObject({
			widthEmu: 400000,
			heightEmu: 400000,
		});
	});

	it('multiplies the extent by the scale above and keeps the captured child space', () => {
		const owner = childSpaceOwnerOf(INNER, { x: 0.5, y: 0.25 });
		expect(owner).toMatchObject({
			chOffXEmu: 0,
			chExtWidthEmu: 1600000,
			chExtHeightEmu: 800000,
			widthEmu: 400000,
			heightEmu: 100000,
		});
	});

	it('is ext / chExt of the owner: the scale its nested groups sit under', () => {
		expect(ancestorScaleBelow(CARD)).toStrictEqual({ x: 0.5, y: 0.5 });
		expect(ancestorScaleBelow(childSpaceOwnerOf(INNER, { x: 0.5, y: 0.5 }))).toStrictEqual({
			x: 0.25,
			y: 0.25,
		});
	});

	it('is 1 when there is no captured child space, and for a top-level group', () => {
		expect(ancestorScaleBelow({ widthEmu: 100, heightEmu: 100 })).toStrictEqual(NO_ANCESTOR_SCALE);
		expect(ancestorScaleOf(undefined)).toBe(NO_ANCESTOR_SCALE);
	});
});

describe('isGroupChildUnchanged under a scaled ancestor', () => {
	// The dot: child-space (100000,100000) 400000x400000 inside INNER, so on screen 0.25 of that.
	const dot = {
		x: 25000 / EMU,
		y: 25000 / EMU,
		width: 100000 / EMU,
		height: 100000 / EMU,
		xEmu: 100000,
		yEmu: 100000,
		widthEmu: 400000,
		heightEmu: 400000,
	};

	it('sees an untouched member as moved when only its own group scale is used (the defect)', () => {
		expect(isGroupChildUnchanged(dot, INNER, EMU)).toBe(false);
	});

	it('sees it as untouched once the scale above is included', () => {
		const owner = childSpaceOwnerOf(INNER, ancestorScaleBelow(CARD));
		expect(isGroupChildUnchanged(dot, owner, EMU)).toBe(true);
	});

	it('still sees a moved member as moved', () => {
		const owner = childSpaceOwnerOf(INNER, ancestorScaleBelow(CARD));
		expect(isGroupChildUnchanged({ ...dot, x: dot.x + 6 }, owner, EMU)).toBe(false);
	});
});

describe('rewrapGroupOwnBox for a nested group', () => {
	// The dot moved 6 render pixels right: 6 * 9525 / 0.25 EMU in INNER's child space.
	const tightBox = {
		chOffXEmu: 100000 + 228600,
		chOffYEmu: 100000,
		chExtWidthEmu: 400000,
		chExtHeightEmu: 400000,
	};

	it('returns its box in the parent child space, through its own scale only', () => {
		expect(rewrapGroupOwnBox(INNER, tightBox, EMU, CARD)).toStrictEqual({
			offXEmu: 500000 + (100000 + 228600) * 0.5,
			offYEmu: 1000000 + 100000 * 0.5,
			extWidthEmu: 200000,
			extHeightEmu: 200000,
		});
	});

	// A group whose render-frame extent is whole pixels (an editor-made or rounded one): 42 px is 400000 EMU, which is
	// 800000 EMU in the parent's child space under the 0.5 above, so it has not been resized.
	it('keeps its own extent while the render-frame pixels still agree with it under the scale above', () => {
		const rounded = { ...INNER, width: 42, height: 21 };
		const out = rewrapGroupOwnBox(
			rounded,
			{ ...tightBox, chExtWidthEmu: 1600000, chExtHeightEmu: 800000 },
			EMU,
			CARD,
		);
		expect(out.extWidthEmu).toBe(800000);
		expect(out.extHeightEmu).toBe(400000);
	});

	it('takes a resized extent back out of the scale above', () => {
		// 84 px wide is 800100 EMU on screen, 1600200 EMU in the parent's child space; scale 1600200 / 1600000.
		const resized = { ...INNER, width: 84 };
		const out = rewrapGroupOwnBox(resized, tightBox, EMU, CARD);
		expect(out.extWidthEmu).toBe(Math.round(400000 * (1600200 / 1600000)));
	});

	it('without the enclosing group it reads the render-frame extent as a resize (the defect)', () => {
		expect(rewrapGroupOwnBox(INNER, tightBox, EMU).extWidthEmu).not.toBe(200000);
	});
});

describe('isOwnPlacementCaptured', () => {
	it('holds at the top level and inside a group with a captured child space', () => {
		expect(isOwnPlacementCaptured(undefined)).toBe(true);
		expect(isOwnPlacementCaptured(CARD)).toBe(true);
	});

	it('does not hold inside a group with no captured child space', () => {
		expect(isOwnPlacementCaptured({ widthEmu: 100, heightEmu: 100 })).toBe(false);
		expect(isOwnPlacementCaptured({ ...CARD, chExtWidthEmu: 0 })).toBe(false);
	});

	it('anchors a group in such a group on its current relative position, not its parsed a:off', () => {
		// Loaded unscaled card (chOff == off), now 0 px from the origin of an editor group.
		const card = {
			chOffXEmu: 1000000,
			chOffYEmu: 1500000,
			chExtWidthEmu: 4000000,
			chExtHeightEmu: 1600000,
			widthEmu: 4000000,
			heightEmu: 1600000,
			x: 0,
			y: 0,
			width: 4000000 / EMU,
			height: 1600000 / EMU,
			xEmu: 1000000,
			yEmu: 1500000,
		};
		const tight = {
			chOffXEmu: 1000000,
			chOffYEmu: 1520000,
			chExtWidthEmu: 4000000,
			chExtHeightEmu: 1580000,
		};
		const editorGroup = { widthEmu: 5000000, heightEmu: 3000000 };
		expect(rewrapGroupOwnBox(card, tight, EMU, editorGroup)).toStrictEqual({
			offXEmu: 0,
			offYEmu: 20000,
			extWidthEmu: 4000000,
			extHeightEmu: 1580000,
		});
		expect(rewrapGroupOwnBox(card, tight, EMU).offXEmu).toBe(1000000);
	});
});
