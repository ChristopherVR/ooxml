// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type { TextRun } from '../model';
import type { TextEffectColor } from '../text-effects';

/** Office's default theme colours, for effects drawn without the document's theme. */
const PALETTE: Record<string, string> = {
	bg1: 'fff',
	tx1: '000',
	bg2: 'e7e6e6',
	tx2: '44546a',
	accent1: '4472c4',
	accent2: 'ed7d31',
	accent3: 'a5a5a5',
	accent4: 'ffc000',
	accent5: '5b9bd5',
	accent6: '70ad47',
	lt1: 'fff',
	dk1: '000',
	lt2: 'e7e6e6',
	dk2: '44546a',
};
const EMU_PER_PX = 9525;

/**
 * A text effect colour as CSS. A theme colour is drawn in Office's default palette (the editing
 * surface does not see the document's theme here) and a luminance modifier is not applied.
 */
export function textEffectColorCss(color: TextEffectColor | undefined, fallback = '000') {
	const hex = color?.srgb ?? PALETTE[color?.scheme ?? ''] ?? fallback;
	const alpha = Math.round(Math.min(color?.alpha ?? 100000, 100000) * 0.00255);
	return `#${hex.length === 3 ? hex.replace(/./g, '$&$&') : hex}${alpha < 255 ? alpha.toString(16).padStart(2, '0') : ''}`;
}

const px = (emu: number) => `${Math.round((emu / EMU_PER_PX) * 100) / 100}px`;

/** The `text-shadow` layers of the `w14` shadow and glow. */
function w14Shadows({
	textShadow: shadow,
	textGlow: glow,
}: Pick<TextRun, 'textShadow' | 'textGlow'>) {
	const layers: string[] = [];
	if (shadow) {
		const angle = (shadow.dir / 60000) * (Math.PI / 180);
		const [x, y] = [Math.cos(angle), Math.sin(angle)].map((unit) => px(unit * shadow.dist));
		layers.push(`${x} ${y} ${px(shadow.blurRad)} ${textEffectColorCss(shadow.color)}`);
	}
	if (glow) layers.push(`0 0 ${px(glow.rad)} ${textEffectColorCss(glow.color, '4472c4')}`);
	return layers;
}

/** Fill and line of the `w14` text fill and outline. */
function w14Paint({
	textFill: fill,
	textOutline: outline,
}: Pick<TextRun, 'textFill' | 'textOutline'>) {
	const css: string[] = [];
	if (fill?.none) css.push('-webkit-text-fill-color:transparent');
	else if (fill?.color) css.push(`color:${textEffectColorCss(fill.color)}`);
	if (outline && !outline.custom)
		css.push(
			`-webkit-text-stroke:${outline.none ? 0 : px(outline.widthEmu)} ${textEffectColorCss(outline.color)}`,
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
	const css: string[] = [];
	const figures = [run.numSpacing, run.numForm]
		.map((value) => FIGURES[value ?? ''])
		.filter(Boolean);
	if (figures.length) css.push(`font-variant-numeric:${figures.join(' ')}`);
	const features = (run.stylisticSets ?? []).map(
		(set) => `"ss${String(set.id).padStart(2, '0')}" ${+set.on}`,
	);
	if (run.contextualAlternates !== undefined) features.push(`"calt" ${+run.contextualAlternates}`);
	if (features.length) css.push(`font-feature-settings:${features.join(',')}`);
	return css;
}

/**
 * CSS for Word's toggle text effects, after Word 16's PDF output: outline strokes hollow letters
 * (filled white when the text also has a shadow), the shadow is a #C0C0C0 copy a 24th of the font
 * size right and down, emboss draws a black copy 0.96 pt up and left of the text and a #999999 one
 * as far down and right, and engrave mirrors it. Emboss and engrave win over a shadow. The `w14`
 * fill, outline, shadow and glow follow; their shadow layers join the toggle effects'.
 * A reflection is not drawn.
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
	shadows.push(...w14Shadows(run));
	if (shadows.length) css.push(`text-shadow:${shadows.join(',')}`);
	css.push(...w14Paint(run));
	return css.join(';');
}
