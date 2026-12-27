import {
	cssFontStack,
	DEFAULT_FONT_FAMILY,
	fontMetrics,
	runFontSizePt,
	type LayoutBorder,
	type LayoutFragment,
	type LayoutLine,
	type TextMeasurer,
} from '../docx/layout/index';
import { escapeSvg, px } from './svg';

/** One straight border: a double line as two, dashes and dots as a dashed stroke. */
export function borderSvg(
	border: LayoutBorder | undefined,
	x: number,
	y: number,
	length: number,
	horizontal: boolean,
): string {
	if (!border || !(border.widthPx > 0) || !(length > 0)) return '';
	const line = (offset: number, width: number, dash = '') => {
		const at = (horizontal ? y : x) + offset + width / 2;
		const path = horizontal
			? `M${px(x)} ${px(at)}h${px(length)}`
			: `M${px(at)} ${px(y)}v${px(length)}`;
		return `<path d="${path}" stroke="${escapeSvg(border.color)}" stroke-width="${px(width)}"${dash}/>`;
	};
	const w = border.widthPx;
	if (border.style === 'double' && w >= 3) return line(0, w / 3) + line((2 * w) / 3, w / 3);
	const dash =
		border.style === 'dotted' ? [w, w] : border.style === 'dashed' ? [3 * w, 2 * w] : undefined;
	return line(0, w, dash && ` stroke-dasharray="${dash.map(px).join(' ')}"`);
}

const fontOf = (fragment: LayoutFragment) => ({
	family: fragment.fontFamily ?? DEFAULT_FONT_FAMILY,
	sizePx: (runFontSizePt(fragment.fontSizePt, !!fragment.script) * 96) / 72,
	...(fragment.fontFallback ? { fallback: fragment.fontFallback } : {}),
	...(fragment.bold ? { bold: true } : {}),
	...(fragment.italic ? { italic: true } : {}),
});

const LEADER_DASH: Readonly<Record<NonNullable<LayoutFragment['leader']>, string | undefined>> = {
	dot: '1 3',
	middleDot: '1 3',
	hyphen: '4 3',
	underscore: undefined,
	heavy: undefined,
};

/** One piece of text on its baseline, at the width the layout gave it whatever font draws it. */
export function fragmentSvg(
	fragment: LayoutFragment,
	line: LayoutLine,
	x: number,
	y: number,
	measurer: TextMeasurer,
): string {
	const font = fontOf(fragment);
	const { ascent, descent } = fontMetrics(measurer, font);
	const top = y + (fragment.topPx ?? 0);
	const box = fragment.boxHeightPx ?? line.heightPx;
	const baseline = top + (box - ascent - descent) / 2 + ascent;
	const left = x + fragment.xPx;
	const color = escapeSvg(fragment.color ?? '#000000');
	if (fragment.leader) {
		const dash = LEADER_DASH[fragment.leader];
		return `<path d="M${px(left)} ${px(baseline - 0.5)}h${px(fragment.widthPx)}" stroke="${color}"${dash ? ` stroke-dasharray="${dash}"` : ''}/>`;
	}
	const text = fragment.text;
	if (!text || fragment.contentControlTag) return '';
	const decoration = [
		fragment.underline && 'underline',
		(fragment.strike || fragment.doubleStrike) && 'line-through',
	]
		.filter(Boolean)
		.join(' ');
	if (!text.trim() && !decoration) return '';
	const rtl = fragment.bidiDirection === 'rtl';
	const spacing = fragment.characterSpacingPx;
	return (
		`<text x="${px(rtl ? left + fragment.widthPx : left)}" y="${px(baseline)}" fill="${color}" ` +
		`font-family="${escapeSvg(cssFontStack(fragment.fontFamily, fragment.fontFallback))}" ` +
		`font-size="${px(font.sizePx)}"` +
		(fragment.bold ? ' font-weight="700"' : '') +
		(fragment.italic ? ' font-style="italic"' : '') +
		(fragment.smallCaps ? ' font-variant="small-caps"' : '') +
		(decoration ? ` text-decoration="${decoration}"` : '') +
		(rtl ? ' direction="rtl"' : '') +
		(spacing
			? ` letter-spacing="${px(spacing)}"`
			: ` textLength="${px(fragment.widthPx)}" lengthAdjust="spacingAndGlyphs"`) +
		` style="white-space:pre">${escapeSvg(text)}</text>`
	);
}
