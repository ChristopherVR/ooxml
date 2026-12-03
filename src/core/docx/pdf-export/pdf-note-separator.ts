import { DEFAULT_FONT_SIZE_PT } from '../layout/units';
import type { LayoutFragment, LayoutLine } from '../layout/result';
import type { DocxPdfPainter } from './pdf-blocks';
import { fillWith } from './pdf-text';
import { inWordPdfPagePoints, wordPdfPx } from './pdf-units';
import {
	wordFragmentDeviceBaselinePx,
	wordPdfPageColumnPx,
	wordPdfPageRowPt,
	wordTextRunStartColumn,
} from './pdf-word-baseline';

/** Word draws the authored separator as a stroke on the font's strikeout rows. */
export function paintNoteSeparator(
	{ page, text, pageHeightPx }: DocxPdfPainter,
	fragment: LayoutFragment,
	line: LayoutLine,
	x: number,
	y: number,
): boolean {
	if (!pageHeightPx || text.origin || !fragment.fontFamily) return false;
	const face = text.fonts.has(fragment.fontFamily)
		? text.fonts.pick(fragment.fontFamily, !!fragment.bold, !!fragment.italic, ' ')?.font
		: undefined;
	if (!face?.strikeout || face.strikeout.thickness <= 0) return false;
	const scale = wordPdfPx((fragment.fontSizePt ?? DEFAULT_FONT_SIZE_PT) / 0.75) / face.unitsPerEm;
	const thickness = wordPdfPx(face.strikeout.thickness * scale);
	if (thickness <= 0 || fragment.widthPx <= 0) return true;
	const baseline = wordFragmentDeviceBaselinePx(text.baseline(fragment, line, y), line, y);
	const ruleTop = baseline - wordPdfPx(face.strikeout.offset * scale);
	const ruleBottom = ruleTop + thickness;
	const startPx = (wordTextRunStartColumn(line, x, fragment.xPx) * 96) / 600;
	const endPx = startPx + wordPdfPx(fragment.widthPx);
	const left = Math.fround(wordPdfPageColumnPx(startPx, page.width / 0.75) * 0.75);
	const right = Math.fround(wordPdfPageColumnPx(endPx, page.width / 0.75) * 0.75);
	const top = wordPdfPageRowPt(ruleTop, pageHeightPx);
	const bottom = wordPdfPageRowPt(ruleBottom, pageHeightPx);
	const boxHeight = wordPdfPx(pageHeightPx) * 0.75;
	const native = (value: number) => Number(value.toPrecision(5));
	inWordPdfPagePoints(page, pageHeightPx, () => {
		if (!fillWith(page, fragment.color)) return;
		page.rect(
			native(left),
			native(bottom),
			native(right - left),
			native(Math.fround(boxHeight - bottom) - Math.fround(boxHeight - top)),
		);
		page.op('f*');
	});
	return true;
}
