// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type { TextRun } from '../model';
import { checkedTextEffects } from '../text-effect-data';
import { wordArtGradientCss, wordArtGradientPaint } from '../../drawingml/word-art-gradient';
import { resolveWordArtTheme } from '../../drawingml/word-art-theme';
import { diagramColorTheme } from '../diagram-theme';
import { isEffectOff, resolveTextEffectColor } from '../text-effect-color';
import type { TextEffectColor } from '../text-effects';
import type { ThemeCatalog } from '../theme-model';

const EMU_PER_PX = 9525;
/** A text effect colour as CSS: `fallback` where it names none or one that is not a colour. */
export function textEffectColorCss(
	color: TextEffectColor | undefined,
	theme?: ThemeCatalog,
	fallback = '000000',
): string {
	const { srgb = fallback, alpha = 0 } = resolveTextEffectColor(color, theme) ?? {};
	const opacity = Math.round((1 - Math.min(Math.max(alpha, 0), 100_000) / 100_000) * 255);
	return `#${srgb.toLowerCase()}${opacity < 255 ? opacity.toString(16).padStart(2, '0') : ''}`;
}

/** A length in EMU as CSS; what is not a number (a collaborator's document) is 0. */
const px = (emu: number) => `${Math.round((emu / EMU_PER_PX) * 100) / 100 || 0}px`;

/** The `text-shadow` layers of the `w14` shadow and glow. */
function w14Shadows(
	{ textShadow: shadow, textGlow: glow }: Pick<TextRun, 'textShadow' | 'textGlow'>,
	theme?: ThemeCatalog,
) {
	const layers: string[] = [];
	if (shadow && !isEffectOff(shadow)) {
		const angle = (shadow.dir / 60000) * (Math.PI / 180);
		const [x, y] = [Math.cos(angle), Math.sin(angle)].map((unit) => px(unit * shadow.dist));
		layers.push(`${x} ${y} ${px(shadow.blurRad)} ${textEffectColorCss(shadow.color, theme)}`);
	}
	if (glow && !isEffectOff(glow))
		layers.push(`0 0 ${px(glow.rad)} ${textEffectColorCss(glow.color, theme, '4472c4')}`);
	return layers;
}

/** Fill and line of the `w14` text fill and outline. */
function w14Paint(
	{ textFill: fill, textOutline: outline }: Pick<TextRun, 'textFill' | 'textOutline'>,
	theme?: ThemeCatalog,
) {
	const css: string[] = [];
	const gradient =
		fill?.gradient &&
		wordArtGradientPaint(
			resolveWordArtTheme({ fill: '000000', gradient: fill.gradient }, diagramColorTheme(theme)),
		);
	if (gradient)
		css.push(
			`background-image:${wordArtGradientCss(gradient)}`,
			'-webkit-background-clip:text;background-clip:text;-webkit-text-fill-color:transparent',
		);
	else if (fill?.none) css.push('-webkit-text-fill-color:transparent');
	else if (fill?.color) {
		const color = textEffectColorCss(fill.color, theme);
		css.push(`color:${color}`);
		// The run's plain colour, on an element inside this one, would hide its transparency.
		if (color.length > 7) css.push(`-webkit-text-fill-color:${color}`);
	}
	if (outline && !outline.custom)
		css.push(
			`-webkit-text-stroke:${outline.none ? 0 : px(outline.widthEmu)} ${textEffectColorCss(outline.color, theme)}`,
		);
	return css;
}

const FIGURES: Record<string, string> = {
	tabular: 'tabular-nums',
	proportional: 'proportional-nums',
	lining: 'lining-nums',
	oldStyle: 'oldstyle-nums',
};

/** Word's number style and form, and its stylistic sets and contextual alternates, as CSS. */
export function typographyStyle(
	run: Pick<TextRun, 'numSpacing' | 'numForm' | 'stylisticSets' | 'contextualAlternates'>,
): string[] {
	const { numSpacing, numForm, stylisticSets, contextualAlternates } = checkedTextEffects(run);
	const css: string[] = [];
	const figures = [numSpacing, numForm].map((value) => FIGURES[value ?? '']).filter(Boolean);
	if (figures.length) css.push(`font-variant-numeric:${figures.join(' ')}`);
	const features = (stylisticSets ?? [])
		.filter((set) => Number.isInteger(set.id))
		.map((set) => `"ss${String(set.id).padStart(2, '0')}" ${+set.on}`);
	if (contextualAlternates !== undefined) features.push(`"calt" ${+contextualAlternates}`);
	if (features.length) css.push(`font-feature-settings:${features.join(',')}`);
	return css;
}

/**
 * CSS for Word's toggle text effects, after Word 16's PDF output: outline strokes hollow letters
 * (filled white when the text also has a shadow), the shadow is a #C0C0C0 copy a 24th of the font
 * size right and down, emboss draws a black copy 0.96 pt up and left of the text and a #999999 one
 * as far down and right, and engrave mirrors it. Emboss and engrave win over a shadow. The `w14`
 * fill, outline, shadow and glow follow; their shadow layers join the toggle effects'.
 * A gradient fills the box of each piece of text. A reflection, a dash and a compound line are not
 * drawn. `theme` resolves theme colours.
 */
export function textEffectStyle(
	run: Pick<
		TextRun,
		| 'outline'
		| 'shadow'
		| 'emboss'
		| 'imprint'
		| 'textShadow'
		| 'textGlow'
		| 'textFill'
		| 'textOutline'
	>,
	theme?: ThemeCatalog,
): string {
	const css: string[] = [];
	const shadows: string[] = [];
	if (run.outline)
		css.push(
			`-webkit-text-stroke:0.6px currentColor;-webkit-text-fill-color:${run.shadow ? '#ffffff' : 'transparent'}`,
		);
	if (run.emboss) shadows.push('-1.28px -1.28px 0 #000000', '1.28px 1.28px 0 #999999');
	else if (run.imprint) shadows.push('1.28px 1.28px 0 #000000', '-1.28px -1.28px 0 #999999');
	else if (run.shadow) shadows.push('0.0417em 0.0417em 0 #c0c0c0');
	const effects = checkedTextEffects(run);
	shadows.push(...w14Shadows(effects, theme));
	// A `text-shadow` would show through letters that are filled by their background.
	if (shadows.length)
		css.push(
			effects.textFill?.gradient
				? `filter:${shadows.map((shadow) => `drop-shadow(${shadow})`).join(' ')}`
				: `text-shadow:${shadows.join(',')}`,
		);
	css.push(...w14Paint(effects, theme));
	return css.join(';');
}
