/**
 * A see-through cell fill lies over the table's background (a table style's `a:tblBg`, the
 * table's own `a:tblPr` fill), in place of the table style's band fill, as PowerPoint draws it.
 */
import { cellColorOpacity } from 'ooxml-core/pptx';
import type { PptxTableCellStyle } from 'ooxml-core/pptx';

import type { TableCellCss } from './table-style';
import { TABLE_BG_SPAN_VAR } from './table-style-bg-settle';

/** Whether something under the cell shows through its own fill. */
export function isTranslucentCellFill(style: PptxTableCellStyle | undefined): boolean {
	switch (style?.fillMode) {
		case 'solid':
			return cellColorOpacity(style.backgroundColor, style.backgroundAlpha) !== undefined;
		case 'pattern':
			return (
				cellColorOpacity(style.patternFillForeground, style.patternFillForegroundAlpha) !==
					undefined ||
				cellColorOpacity(style.patternFillBackground, style.patternFillBackgroundAlpha) !==
					undefined
			);
		case 'gradient':
			return Boolean(style.gradientFillStops?.some((stop) => (stop.opacity ?? 1) < 1));
		case 'image':
			return (style.backgroundImageFillOpacity ?? 1) < 1;
		default:
			return false;
	}
}

const PAINT_KEYS = [
	'background',
	'backgroundColor',
	'backgroundImage',
	'backgroundSize',
	'backgroundPosition',
	'backgroundRepeat',
] as const;

/** Drop the band's paint from `css` and put `own`'s over `under`. */
export function layerCellFill(
	css: TableCellCss,
	own: TableCellCss,
	under: TableCellCss | undefined,
): void {
	for (const key of PAINT_KEYS) delete css[key];
	const underImage = under?.backgroundImage ?? under?.background;
	const color = own.backgroundColor;
	const ownImage =
		own.backgroundImage ??
		own.background ??
		(color && color !== 'transparent' ? `linear-gradient(${color}, ${color})` : undefined);
	if (!under || !underImage) {
		for (const key of PAINT_KEYS) {
			if (own[key] !== undefined) css[key] = own[key];
		}
		if (under?.backgroundColor) {
			// The table's colour lies below every layer of the cell's own.
			if (ownImage) css.backgroundImage = ownImage;
			delete css.background;
			css.backgroundColor = under.backgroundColor;
		}
		return;
	}
	if (under[TABLE_BG_SPAN_VAR] !== undefined) css[TABLE_BG_SPAN_VAR] = ownImage ? 2 : 1;
	const list = (top: unknown, bottom: unknown, fallback: string): string =>
		ownImage ? `${top ?? fallback}, ${bottom ?? fallback}` : String(bottom ?? fallback);
	css.backgroundImage = ownImage ? `${ownImage}, ${underImage}` : underImage;
	css.backgroundSize = list(own.backgroundSize, under.backgroundSize, 'auto');
	css.backgroundPosition = list(own.backgroundPosition, under.backgroundPosition, '0% 0%');
	css.backgroundRepeat = list(own.backgroundRepeat, under.backgroundRepeat, 'repeat');
	css.backgroundColor = under.backgroundColor ?? 'transparent';
}
