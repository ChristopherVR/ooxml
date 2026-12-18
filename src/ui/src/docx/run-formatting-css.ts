import {
	resolveThemeColorReference,
	type DocumentModel,
	type RunFormatting,
} from 'ooxml-core/docx';
import { ligatureStyle, resolveThemeFontReference, textEffectStyle } from 'ooxml-core/docx/ui';
import { cssFontStack, runFontSizePt } from 'ooxml-core/docx/layout';

type Theme = NonNullable<DocumentModel['theme']>;

export function themeFontOf(
	formatting: RunFormatting,
	theme: Theme | undefined,
): string | undefined {
	return theme ? resolveThemeFontReference(theme, formatting.fontTheme?.ascii, 'ascii') : undefined;
}

const safeColor = (value: string | undefined) =>
	value && /^#[0-9a-f]{6}$/i.test(value) ? value : undefined;

/** CSS for inherited run formatting; direct formatting still renders through the run's own marks. */
export function runFormattingCss(
	formatting: RunFormatting,
	theme?: Theme,
	direct: RunFormatting = {},
	fontFallbacks?: DocumentModel['fontFallbacks'],
): string {
	const css: string[] = [];
	const script =
		formatting.verticalAlign === 'superscript' || formatting.verticalAlign === 'subscript';
	if (formatting.ligatures) css.push(ligatureStyle(formatting.ligatures));
	// Word toggle properties cancel out when set at an odd number of levels; a direct toggle that the
	// hierarchy cancels still renders its mark, so the decoration (inside the mark) resets it.
	if (formatting.bold) css.push('font-weight:700');
	else if (direct.bold) css.push('font-weight:400');
	if (formatting.italic) css.push('font-style:italic');
	else if (direct.italic) css.push('font-style:normal');
	const lines = [
		formatting.underline ? 'underline' : '',
		formatting.strike || formatting.doubleStrike ? 'line-through' : '',
	].filter(Boolean);
	if (lines.length) css.push(`text-decoration-line:${lines.join(' ')}`);
	if (
		formatting.underline &&
		formatting.underlineStyle === 'dotted' &&
		direct.underline === undefined &&
		direct.underlineStyle === undefined &&
		!formatting.strike &&
		!formatting.doubleStrike
	)
		css.push('text-decoration-style:dotted');
	else if (formatting.doubleStrike && !formatting.strike && !formatting.underline)
		css.push('text-decoration-style:double');
	if (formatting.caps) css.push('text-transform:uppercase');
	else if (direct.caps) css.push('text-transform:none');
	// The longhand: the font-variant shorthand would turn the run's ligatures back on (#444).
	if (formatting.smallCaps) css.push('font-variant-caps:small-caps');
	else if (direct.smallCaps) css.push('font-variant-caps:normal');
	const effect = textEffectStyle(formatting, theme);
	if (
		!effect &&
		(direct.outline === false ||
			direct.shadow === false ||
			direct.emboss === false ||
			direct.imprint === false)
	)
		css.push('text-shadow:none;-webkit-text-stroke:0;-webkit-text-fill-color:currentColor');
	// A size can come from a collaboration peer: only a number may reach the CSS.
	if (Number.isFinite(formatting.fontSize) && formatting.fontSize)
		css.push(`font-size:${runFontSizePt(formatting.fontSize, script)}pt`);
	if (formatting.verticalAlign && direct.verticalAlign === undefined)
		css.push(
			`vertical-align:${formatting.verticalAlign === 'baseline' ? 'baseline' : formatting.verticalAlign === 'superscript' ? 'super' : 'sub'}`,
		);
	const family = themeFontOf(formatting, theme) ?? formatting.fontFamily;
	// The metric-compatible stack Print Layout measures with (Calibri, then Carlito), so a loaded
	// clone paints here too and Web Layout breaks lines like the pages.
	if (family)
		css.push(`font-family:${cssFontStack(family, fontFallbacks?.get(family.toLowerCase()))}`);
	const color =
		(formatting.colorTheme && theme
			? safeColor(resolveThemeColorReference(formatting.colorTheme, theme))
			: undefined) ?? safeColor(formatting.color);
	if (color) css.push(`color:${color}`);
	// After the colour: a `w14:textFill` is what Word fills the text with.
	if (effect) css.push(effect);
	// Theme references repaint with the document theme; their cached colours sit on the marks.
	if (theme) {
		const underline =
			formatting.underline &&
			formatting.underlineColorTheme &&
			safeColor(resolveThemeColorReference(formatting.underlineColorTheme, theme));
		if (underline) css.push(`text-decoration-color:${underline}`);
	}
	const themedShading =
		theme && formatting.shadingThemeFill
			? safeColor(resolveThemeColorReference(formatting.shadingThemeFill, theme))
			: undefined;
	// Literal run shading is already on the outer mark when direct. Inherited
	// shading needs a decoration, but a direct highlight must remain visible.
	const shading =
		themedShading ??
		(direct.shadingFill === undefined &&
		direct.shadingThemeFill === undefined &&
		direct.highlight === undefined
			? safeColor(formatting.shadingFill)
			: undefined);
	if (shading) css.push(`background-color:${shading}`);
	if (formatting.characterSpacingTwips !== undefined)
		css.push(`letter-spacing:${formatting.characterSpacingTwips / 20}pt`);
	// Direct position lives on its mark, including in read-only previews. Applying it to an inner
	// decoration too would move the baseline twice.
	if (formatting.positionHalfPoints !== undefined && direct.positionHalfPoints === undefined) {
		if (script && direct.verticalAlign === undefined)
			css.push('position:relative', `top:${-formatting.positionHalfPoints / 2}pt`);
		else css.push(`vertical-align:${formatting.positionHalfPoints / 2}pt`);
	}
	if (formatting.kerningHalfPoints !== undefined) {
		const threshold = formatting.kerningHalfPoints / 2;
		css.push(
			`font-kerning:${threshold > 0 && (formatting.fontSize ?? 11) >= threshold ? 'normal' : 'none'}`,
		);
	}
	return css.join(';');
}
