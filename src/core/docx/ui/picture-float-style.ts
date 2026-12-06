// Where a floating picture sits on the editing surface (Draft view), which has no pages: its
// horizontal position from `wp:positionH` (offset, percentage or alignment against the column,
// margins or page) as CSS lengths from the anchor paragraph's left edge, its vertical offset from
// the paragraph (or, for page and margin anchors, from the top margin, which is exact for an
// anchor on the first page), and in front of or behind the text for `wrapNone`. The page geometry
// comes from the paper's `--dve-page-width` and `--dve-margin-*` properties. Print Layout and PDF
// export place every anchor exactly; this is the editing surface's approximation of them.
import type { PicturePlacement } from '../inline-model';

export interface PictureFloatStyle {
	classes: string[];
	style: Record<string, string>;
}

const px = (value: number) => `${Math.round(value * 100) / 100}px`;
const MARGIN_LEFT = 'var(--dve-margin-left, 96px)';
const MARGIN_RIGHT = 'var(--dve-margin-right, 96px)';
const PAGE_WIDTH = 'var(--dve-page-width, 816px)';

/** The left and width of the area `relativeFrom` names, from the paragraph's left edge. */
function horizontalArea(from: PicturePlacement['relativeFrom']): { left: string; width: string } {
	switch (from) {
		case 'page':
			return { left: `(-1 * ${MARGIN_LEFT})`, width: PAGE_WIDTH };
		case 'leftMargin':
		case 'insideMargin':
			return { left: `(-1 * ${MARGIN_LEFT})`, width: MARGIN_LEFT };
		case 'rightMargin':
		case 'outsideMargin':
			return { left: '100%', width: MARGIN_RIGHT };
		default:
			return { left: '0px', width: '100%' };
	}
}

/** The picture's left edge from the paragraph's left edge, as a CSS length. */
export function pictureLeft(placement: PicturePlacement, widthPx: number): string {
	const area = horizontalArea(placement.relativeFrom);
	if (placement.align) {
		const side =
			placement.align === 'right' || placement.align === 'outside'
				? 1
				: placement.align === 'center'
					? 0.5
					: 0;
		return `calc(${area.left} + (${area.width} - ${px(widthPx)}) * ${side})`;
	}
	if (placement.offsetXPercent !== undefined)
		return `calc(${area.left} + ${area.width} * ${placement.offsetXPercent / 100})`;
	return `calc(${area.left} + ${px(placement.offsetXPx ?? 0)})`;
}

/** The picture's top edge from the anchor paragraph's top edge, as a CSS length. */
export function pictureTop(placement: PicturePlacement): string {
	const fromPage = placement.relativeFromV === 'page' || placement.relativeFromV === 'topMargin';
	const offset = placement.alignV ? 0 : (placement.offsetYPx ?? 0);
	return fromPage ? `calc(${px(offset)} - var(--dve-margin-top, 96px))` : px(offset);
}

function parse(value: unknown): PicturePlacement | undefined {
	if (typeof value !== 'string') return undefined;
	try {
		const parsed: unknown = JSON.parse(value);
		return parsed && typeof parsed === 'object' ? (parsed as PicturePlacement) : undefined;
	} catch {
		return undefined;
	}
}

/**
 * The classes and inline style of a floating picture on the editing surface: absolute in front of
 * or behind the text for `wrapNone`, on a line of its own at its horizontal position for top and
 * bottom wrapping, and floated to the side it is nearer to (at its position, the text on the other
 * side) for square, tight and through wrapping. Undefined for a picture in line with text.
 */
export function pictureFloatStyle(value: unknown, widthPx: number): PictureFloatStyle | undefined {
	const placement = parse(value);
	if (!placement) return undefined;
	const left = pictureLeft(placement, widthPx);
	const paragraphTop = !placement.relativeFromV || placement.relativeFromV === 'paragraph';
	const below = paragraphTop && !placement.alignV ? Math.max(0, placement.offsetYPx ?? 0) : 0;
	if (placement.wrap === 'none')
		return {
			classes: [
				'dve-float-absolute',
				placement.behindText ? 'dve-float-behind' : 'dve-float-front',
			],
			style: { left, top: pictureTop(placement) },
		};
	const vertical = placement.wrapVerticalPx;
	const marginTop = px(below + (vertical?.top ?? 0));
	const marginBottom = px(vertical?.bottom ?? 0);
	if (placement.wrap === 'topAndBottom')
		return {
			classes: ['dve-float-line'],
			style: { 'margin-left': left, 'margin-top': marginTop, 'margin-bottom': marginBottom },
		};
	const sides = placement.wrapSidesPx ?? { left: 12, right: 12 };
	// The side the picture is nearer to: its centre in the right half (of a 6.5 in column, or an
	// 8.5 in page) floats it right.
	const middle = placement.relativeFrom === 'page' ? 408 : 312;
	const right =
		placement.align === 'right' ||
		placement.align === 'outside' ||
		placement.relativeFrom === 'rightMargin' ||
		(placement.offsetXPercent !== undefined
			? placement.offsetXPercent > 50
			: !placement.align && (placement.offsetXPx ?? 0) + widthPx / 2 > middle);
	return right
		? {
				classes: ['dve-float-side', 'dve-float-side-right'],
				style: {
					'margin-right': `calc(100% - ${left} - ${px(widthPx)})`,
					'margin-left': px(sides.left),
					'margin-top': marginTop,
					'margin-bottom': marginBottom,
				},
			}
		: {
				classes: ['dve-float-side', 'dve-float-side-left'],
				style: {
					'margin-left': left,
					'margin-right': px(sides.right),
					'margin-top': marginTop,
					'margin-bottom': marginBottom,
				},
			};
}
