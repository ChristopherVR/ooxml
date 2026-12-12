import { parsePath, pathOperators } from '../../pdf/write/pdf-path';
import { ellipse } from '../../pdf/write/pdf-svg-shapes';
import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { LayoutFontSpec, LayoutFragment, TextMeasurer } from '../layout/index';
import { graphemesOf } from '../layout/text-breaks';
import { effectiveTextScalePercent } from '../simple-types';

// A mark is decoration. Adding a second text layer for it would change copied and searched text.
const disc = pathOperators(parsePath(ellipse(0, 0, 1, 1)!)!).join(' ');
const ring = disc + ' ' + pathOperators(parsePath(ellipse(0, 0, 0.72, 0.72)!)!).join(' ');
const sesame = '0.8 -1 m 1 0.5 0.1 1 -0.8 1 c 0 0.2 -1 -0.5 0.8 -1 c h';
const decimal = (value: number) => Number(value.toFixed(4));

/** Paint at grapheme centres in visual order. Scale to the final, justified fragment width. */
export function paintEmphasis(
	page: PdfVectorPage,
	fragment: LayoutFragment,
	text: string,
	font: LayoutFontSpec,
	measurer: TextMeasurer,
	left: number,
	baseline: number,
): void {
	const mark = fragment.emphasis;
	if (!mark || mark === 'none' || !(fragment.widthPx > 0)) return;
	const glyphs = graphemesOf(text);
	const scale = effectiveTextScalePercent(fragment.textScalePercent) / 100;
	const widths = glyphs.map((char) =>
		Math.max(0, measurer.widthOf(char, font) * scale + (fragment.characterSpacingPx ?? 0)),
	);
	const total = widths.reduce((sum, width) => sum + width, 0);
	if (!(total > 0)) return;
	const radius = decimal(font.sizePx * (mark === 'circle' ? 0.16 : mark === 'comma' ? 0.15 : 0.09));
	const y = decimal(baseline + font.sizePx * (mark === 'underDot' ? 0.42 : -1.1));
	const path = mark === 'circle' ? ring : mark === 'comma' ? sesame : disc;
	let position = 0;
	for (const [index, width] of widths.entries()) {
		if (width > 0 && !/^[\s\p{P}\p{Cf}]+$/u.test(glyphs[index]!)) {
			const x = decimal(left + ((position + width / 2) * fragment.widthPx) / total);
			page.op(`q ${radius} 0 0 ${radius} ${x} ${y} cm ${path} f* Q`);
		}
		position += width;
	}
}
