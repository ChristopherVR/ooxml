// How the letters of WordArt made in Excel are painted: their fill or gradient, their outline and
// their effects, which the painters of a shape's own effects draw.
import { createSvg } from '../../drawingml/svg-elements';
import type { DrawingColorTheme } from '../../drawingml/drawing-color';
import type { WordArtStyle } from '../../drawingml/word-art';
import { wordArtGradientPaint, wordArtOpacity } from '../../drawingml/word-art-gradient';
import { appendWordArtGradient } from '../../drawingml/word-art-svg';
import { resolveWordArtTheme } from '../../drawingml/word-art-theme';
import { buildXml, elements } from '../../xml/index';
import type { ThemePalette } from '../model';
import type { OfficeWordArt } from '../model-shapes';
import { officeWordArtStyle } from '../office-word-art';
import { loadedXlsxShapePaintKit } from './shape-paint-engine';
import { shapeStroke } from './shape-paint';
import { escapeSvg } from './svg-escape';

export interface OfficeWordArtPaint {
	/** The style in the colours of the theme, without what `wrap` draws. */
	style: WordArtStyle;
	/** The attributes of a `<text>`: its fill and outline. */
	attributes: string;
	/** The text in the case it is shown in. */
	cased(text: string): string;
	/** Draws the effects of `content`, whose letters are in `box`. */
	wrap(content: string, box: { x: number; y: number; w: number; h: number }): string;
}

export function officeWordArtPaint(
	look: OfficeWordArt,
	{
		theme,
		colors,
		scale,
		defs,
		id,
		aspect,
	}: {
		theme: ThemePalette | undefined;
		colors: DrawingColorTheme;
		scale: number;
		defs: string[];
		id: string;
		/** About how many times as wide as high a line is. */
		aspect: number;
	},
): OfficeWordArtPaint {
	const {
		shadow: _shadow,
		glow: _glow,
		reflection: _reflection,
		...style
	} = resolveWordArtTheme(officeWordArtStyle(look, colors), colors);
	const gradient = wordArtGradientPaint(style);
	const opacity = gradient ? 1 : wordArtOpacity(style.fillColor);
	let fill = `#${style.fill}`;
	if (gradient) {
		const holder = createSvg();
		appendWordArtGradient(holder, `${id}fill`, gradient, aspect);
		defs.push(...elements(holder).flatMap((node) => elements(node).map((item) => buildXml(item))));
		fill = `url(#${id}fill)`;
	}
	const stroke = look.line && shapeStroke({ line: look.line }, scale, theme);
	const line =
		stroke && stroke.stroke !== 'none'
			? ` stroke="${escapeSvg(stroke.stroke)}" stroke-width="${Math.round(stroke.width * 100) / 100}" stroke-linejoin="round"${stroke.dash ? ` stroke-dasharray="${escapeSvg(stroke.dash)}"` : ''}`
			: '';
	return {
		style,
		attributes: ` data-letters="" fill="${fill}"${opacity < 1 ? ` fill-opacity="${opacity}"` : ''}${line}`,
		cased: (text) => (look.caps ? text.toLocaleUpperCase() : text),
		wrap: (content, box) =>
			loadedXlsxShapePaintKit()?.paintShapeEffects(
				content,
				box,
				look.effects ?? [],
				`${id}text`,
				scale,
				theme,
				defs,
				true,
			) ?? content,
	};
}
