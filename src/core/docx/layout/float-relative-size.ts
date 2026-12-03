import { EMU_PER_PIXEL, EMU_PER_POINT, TWIPS_PER_POINT } from '../../units/constants';
import type { DrawingRelativeSize } from '../inline-model';
import type { LayoutFloat, LayoutPageGeometry } from './input';
import { pxToTwips, twipsToPx } from './units';
import { signedTwips } from '../units';

export type DrawingSizePage = Omit<LayoutPageGeometry, 'drawingSizePage'> & {
	insideOnRight?: boolean;
};

const EMU_PER_TWIP = EMU_PER_POINT / TWIPS_PER_POINT;

function effectTwips(px: number): number {
	return Math.trunc(Math.round(px * EMU_PER_PIXEL) / EMU_PER_TWIP);
}

function relativeSizePx(
	reference: { fraction: number },
	basePx: number,
	beforePx: number,
	afterPx: number,
): number {
	const scale = Math.trunc(reference.fraction * 1000 + 1e-9) / 1000;
	const size = pxToTwips(basePx * scale) - effectTwips(beforePx) - effectTwips(afterPx);
	return twipsToPx(signedTwips(Math.max(1, size)));
}

function widthBase(
	page: DrawingSizePage,
	from: NonNullable<DrawingRelativeSize['width']>['from'],
): number {
	switch (from) {
		case 'page':
			return page.widthPx;
		case 'margin':
			return page.widthPx - page.marginLeftPx - page.marginRightPx;
		case 'leftMargin':
			return page.marginLeftPx;
		case 'rightMargin':
			return page.marginRightPx;
		case 'insideMargin':
			return page.insideOnRight ? page.marginRightPx : page.marginLeftPx;
		case 'outsideMargin':
			return page.insideOnRight ? page.marginLeftPx : page.marginRightPx;
	}
}

function heightBase(
	page: DrawingSizePage,
	from: NonNullable<DrawingRelativeSize['height']>['from'],
): number {
	switch (from) {
		case 'page':
			return page.heightPx;
		case 'margin':
			return page.heightPx - page.marginTopPx - page.marginBottomPx;
		case 'topMargin':
			return page.marginTopPx;
		case 'bottomMargin':
			return page.marginBottomPx;
		case 'insideMargin':
			return page.insideOnRight ? page.marginBottomPx : page.marginTopPx;
		case 'outsideMargin':
			return page.insideOnRight ? page.marginTopPx : page.marginBottomPx;
	}
}

/** The percentage sizes the effect box. Draw and wrap with the resulting inner extent. */
export function sizeRelativeFloat(
	float: LayoutFloat,
	page: DrawingSizePage | undefined,
): LayoutFloat {
	if (!page || !float.relativeSize) return float;
	const { width, height } = float.relativeSize;
	const effects = float.effectExtentPx;
	const widthPx = width
		? relativeSizePx(
				width,
				widthBase(page, width.from),
				effects?.left ?? 0,
				effects?.right ?? 0,
			)
		: float.widthPx;
	const heightPx = height
		? relativeSizePx(
				height,
				heightBase(page, height.from),
				effects?.top ?? 0,
				effects?.bottom ?? 0,
			)
		: float.heightPx;
	const { relativeSize: _size, paintAtSize, ...anchor } = float;
	const paint = widthPx !== float.widthPx || heightPx !== float.heightPx ? paintAtSize?.(widthPx, heightPx) : undefined;
	return { ...anchor, widthPx, heightPx, ...paint };
}

/** Sizing in a header, footer or cell still uses the physical page rather than its flow area. */
export function drawingSizePage(page: LayoutPageGeometry, pageNumber: number): DrawingSizePage {
	const physical = page.drawingSizePage ?? page;
	return {
		widthPx: physical.widthPx,
		heightPx: physical.heightPx,
		marginTopPx: physical.marginTopPx,
		marginRightPx: physical.marginRightPx,
		marginBottomPx: physical.marginBottomPx,
		marginLeftPx: physical.marginLeftPx,
		insideOnRight: page.drawingSizePage?.insideOnRight ?? pageNumber % 2 === 0,
	};
}

export function drawingSizeKey(page: DrawingSizePage): string {
	return `${page.widthPx},${page.heightPx},${page.marginTopPx},${page.marginRightPx},${page.marginBottomPx},${page.marginLeftPx},${page.insideOnRight ? 1 : 0}`;
}
