import { eighthPoints } from '../units';
import type { TableBorderSide } from '../table-model';

/**
 * The border Word's Home > Character Border applies: a single line of half a point in the
 * automatic colour, with no space (`<w:bdr w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).
 */
export const CHARACTER_BORDER: Readonly<TableBorderSide> = Object.freeze({
	style: 'single' as const,
	sizeEighthPoints: eighthPoints(4),
	spacePoints: 0,
});

/** Whether a run border (`w:bdr`) draws a line: `none` and `nil` switch it off. */
export function characterBorderShown(border: TableBorderSide | undefined): boolean {
	return !!border && border.style !== 'none' && border.style !== 'nil';
}

const CSS_STYLES: Record<string, string> = {
	double: 'double',
	dotted: 'dotted',
	dashed: 'dashed',
	dashSmallGap: 'dashed',
	dotDash: 'dashed',
	dotDotDash: 'dashed',
	triple: 'double',
	inset: 'inset',
	outset: 'outset',
};

/**
 * The CSS that draws a run border on the editing surface: the line in its style, width and
 * colour (the text's own colour for `auto`), with `w:space` as padding inside it.
 */
export function characterBorderStyle(border: TableBorderSide | undefined): string {
	if (!characterBorderShown(border)) return '';
	const side = border!;
	const width = Math.max(0.25, (side.sizeEighthPoints ?? 4) / 8);
	const style = CSS_STYLES[side.style ?? 'single'] ?? 'solid';
	const color =
		side.color && /^#?[0-9a-f]{6}$/i.test(side.color)
			? `#${side.color.replace(/^#/, '')}`
			: 'currentColor';
	const css = [`border:${width}pt ${style} ${color}`];
	if (side.spacePoints) css.push(`padding:0 ${side.spacePoints}pt`);
	return css.join(';');
}
