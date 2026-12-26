/**
 * The CSS and HTML attributes of a table as Word reads them when it opens a page, measured in Word
 * 16.0.20625: a table that says nothing has 15 twips of cell spacing and of cell margin, and its
 * cells stand in the middle of their rows. A pixel is 15 twips; Word itself takes the pixels of
 * `cellpadding`, `cellspacing` and a row's `height` at the resolution of the screen.
 */
import type { TableCellMargins } from '../table-model';
import { signedTwips } from '../units';
import { cssPoints } from './css';
import {
	SIDES,
	bordersOf,
	cssColour,
	perSide,
	tokensOf,
	type Css,
	type Side,
} from './table-css-borders';
import type { ClipboardCell, ClipboardRow, ClipboardTable } from './table-data';

export type Attributes = ReadonlyMap<string, string>;

/** A length in twips. An `em` counts as 12 points, a number alone as pixels where allowed. */
function lengthOf(value: string | undefined, bare = false): number | undefined {
	const text = value?.trim() ?? '';
	const em = /^(\d+(?:\.\d+)?|\.\d+)r?em$/i.exec(text);
	if (em) return Math.round(Number(em[1]) * 240);
	const points = cssPoints(bare && /^\d+(\.\d+)?$/.test(text) ? `${text}px` : text);
	return points === undefined ? undefined : Math.round(points * 20);
}

const percentOf = (value: string | undefined): number | undefined => {
	const match = /^\s*(\d+(?:\.\d+)?)%\s*$/.exec(value ?? '');
	return match ? Number(match[1]) / 100 : undefined;
};

function marginsOf(css: Css): TableCellMargins | undefined {
	const out: TableCellMargins = {};
	const put = (side: Side, value: string) => {
		const twips = lengthOf(value);
		if (twips !== undefined) out[side] = signedTwips(Math.max(0, twips));
	};
	for (const [name, value] of css) {
		if (name === 'padding') {
			const sides = perSide(value);
			for (const side of SIDES) put(side, sides[side]);
		} else {
			const side = /^padding-(top|right|bottom|left)$/.exec(name)?.[1] as Side | undefined;
			if (side) put(side, value);
		}
	}
	return Object.keys(out).length ? out : undefined;
}

/** The fill of an element. `transparent` gives none and hides the one behind it: `null`. */
export function fillOf(css: Css, attributes: Attributes): string | null | undefined {
	let fill: string | null | undefined = cssColour(attributes.get('bgcolor'));
	for (const [name, value] of css) {
		if (name !== 'background' && name !== 'background-color') continue;
		const parts = tokensOf(value);
		const colour = parts.map(cssColour).find((each) => each && each !== 'auto');
		if (colour) fill = colour;
		else if (/^(transparent|none|rgba\(.*,\s*0(\.0+)?\s*\))$/i.test(value)) fill = null;
	}
	return fill;
}

const VERTICAL = {
	top: 'top',
	baseline: 'top',
	middle: 'center',
	center: 'center',
	bottom: 'bottom',
};

/** `vertical-align` or `valign`, if it is one Word has. */
export function verticalOf(css: Css, attributes: Attributes): ClipboardCell['verticalAlign'] {
	const name = (css.get('vertical-align') ?? attributes.get('valign') ?? '').toLowerCase();
	return Object.hasOwn(VERTICAL, name)
		? (VERTICAL[name as keyof typeof VERTICAL] as 'top' | 'center' | 'bottom')
		: undefined;
}

function sizeOf(
	css: Css,
	attributes: Attributes,
): Pick<ClipboardCell, 'widthTwips' | 'widthPercent'> {
	const value = css.get('width') ?? attributes.get('width');
	const widthPercent = percentOf(value);
	if (widthPercent) return { widthPercent };
	const widthTwips = lengthOf(value, !css.has('width'));
	return widthTwips ? { widthTwips } : {};
}

export const isMirrored = (css: Css, attributes: Attributes): boolean =>
	css.get('mso-table-dir') === 'bidi' ||
	(attributes.get('dir') ?? css.get('direction') ?? '').toLowerCase() === 'rtl';

/** The side of the page a table stands at, as its own first side or as its last. */
function placeOf(css: Css, attributes: Attributes, around: string, mirrored: boolean) {
	const own = (attributes.get('align') ?? '').toLowerCase();
	const margins = tokensOf(css.get('margin') ?? '');
	const auto = (side: Side, at: number) =>
		(css.get(`margin-${side}`) ?? margins[at] ?? margins[1]) === 'auto';
	// A table with text around it says where it floats; it comes in at the start of a line.
	const seen = css.has('mso-table-lspace')
		? undefined
		: auto('left', 3) && auto('right', 1)
			? 'center'
			: own || around;
	if (seen === 'center') return 'center';
	return seen === (mirrored ? 'left' : 'right') ? 'right' : undefined;
}

const number = (value: string | undefined): number | undefined =>
	value !== undefined && /^\s*\d{1,6}\s*$/.test(value) ? Number(value) : undefined;

/** Half the gap between the cells of a table, or undefined when they share their borders. */
function spacingOf(css: Css, attributes: Attributes): number | undefined {
	if (css.get('border-collapse') === 'collapse') return undefined;
	const own = lengthOf(css.get('mso-cellspacing'));
	if (own !== undefined) return Math.round(own / 2);
	const gap = lengthOf(css.get('border-spacing')?.split(' ')[0]);
	if (gap !== undefined) return Math.round(gap / 2);
	const pixels = number(attributes.get('cellspacing'));
	return pixels === undefined ? 15 : Math.round(pixels * 7.5);
}

/** What a `<table>` says of itself; `around` is the alignment of the block it stands in. */
export function tableOfCss(css: Css, attributes: Attributes, around: string): ClipboardTable {
	const mirrored = isMirrored(css, attributes);
	const line = number(attributes.get('border'));
	const colour = cssColour(attributes.get('bordercolor')) ?? 'auto';
	const borders = bordersOf(
		css,
		line ? { style: 'outset', points: line * 0.75, colour } : undefined,
		{ cell: false, mirrored },
	);
	const pixels = number(attributes.get('cellpadding'));
	const every = signedTwips(pixels === undefined ? 15 : pixels * 15);
	const alignment = placeOf(css, attributes, around, mirrored);
	const indent =
		css.has('mso-table-lspace') || alignment ? undefined : lengthOf(css.get('margin-left'));
	const spacing = spacingOf(css, attributes);
	const layout = css.get('mso-table-layout-alt') ?? css.get('table-layout');
	const size = sizeOf(css, attributes);
	return {
		...size,
		...(layout === 'fixed' && { layout: 'fixed' as const }),
		...(mirrored && { rightToLeft: true as const }),
		...(alignment && { alignment }),
		...(indent && { indentTwips: indent }),
		...(borders && { borders }),
		cellMargins: marginsOf(new Map([['padding', css.get('mso-padding-alt') ?? '']])) ?? {
			top: every,
			right: every,
			bottom: every,
			left: every,
		},
		...(spacing !== undefined && { cellSpacing: spacing }),
	};
}

export function rowOfCss(css: Css, attributes: Attributes, header: boolean): ClipboardRow {
	const height = lengthOf(css.get('height')) ?? lengthOf(attributes.get('height'), true);
	const before = lengthOf(css.get('mso-row-margin-left'));
	const after = lengthOf(css.get('mso-row-margin-right'));
	return {
		...(height && {
			heightTwips: height,
			heightRule:
				css.get('mso-height-rule') === 'exactly' ? ('exact' as const) : ('atLeast' as const),
		}),
		...(header && { header: true as const }),
		...((css.get('page-break-inside') ?? css.get('break-inside')) === 'avoid' && {
			cantSplit: true as const,
		}),
		...(before && { widthBeforeTwips: before }),
		...(after && { widthAfterTwips: after }),
	};
}

/** The direction of text that is turned; browsers and Word name it differently. */
function directionOf(css: Css): ClipboardCell['textDirection'] {
	const mode = css.get('writing-mode');
	if (css.get('mso-rotate') === '90' || mode === 'sideways-lr') return 'btLr';
	if (mode === 'vertical-lr' || mode === 'tb-rl') return 'tbRl';
	return mode === 'vertical-rl' || css.get('layout-flow') === 'vertical' ? 'tbRlV' : undefined;
}

/** What a cell says of itself, over what its table and row give all their cells. */
export function cellOfCss(
	css: Css,
	attributes: Attributes,
	table: { mirrored: boolean; line: string | undefined; margins: TableCellMargins | undefined },
	inherited: { fill: string | null | undefined; vertical: ClipboardCell['verticalAlign'] },
): ClipboardCell {
	const colour = table.line && cssColour(table.line);
	const borders = bordersOf(
		css,
		table.line ? { style: 'inset', points: 0.75, colour: colour || 'auto' } : undefined,
		{ cell: true, mirrored: table.mirrored },
	);
	const own = marginsOf(css);
	const margins =
		own && SIDES.some((side) => (own[side] ?? table.margins?.[side]) !== table.margins?.[side])
			? own
			: undefined;
	const fill = fillOf(css, attributes);
	const shading = fill === undefined ? inherited.fill : fill;
	const vertical = verticalOf(css, attributes) ?? inherited.vertical ?? 'center';
	const textDirection = directionOf(css);
	return {
		...sizeOf(css, attributes),
		...(borders && { borders }),
		...(margins && { margins }),
		...(shading && { shadingFill: shading }),
		...(vertical !== 'top' && { verticalAlign: vertical }),
		...(textDirection && { textDirection }),
	};
}
