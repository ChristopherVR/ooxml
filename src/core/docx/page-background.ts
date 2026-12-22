import { children, first, getW, makeW, WORD_NS, type XmlDocument, type XmlElement } from './xml';
import {
	fractionToThemeByte,
	isThemeColorToken,
	resolveThemeColorReference,
	themeByteToFraction,
} from './theme-color';
import type { ThemeCatalog, ThemeColorReference } from './theme-model';

/** `w:background` literal colours are six hex digits. */
const HEX = /^[0-9a-fA-F]{6}$/;

interface PageColorModel {
	pageColor?: string | undefined;
	pageColorTheme?: ThemeColorReference | undefined;
	theme?: ThemeCatalog | undefined;
}

/** The theme colour of `w:document/w:background` (`w:themeColor`, tint, shade), if it has one. */
export function parsePageBackgroundTheme(
	root: XmlElement | null | undefined,
): ThemeColorReference | undefined {
	const background = first(root, 'background');
	const token = getW(background, 'themeColor');
	if (!token || !isThemeColorToken(token)) return undefined;
	const reference: ThemeColorReference = { token };
	const tint = themeByteToFraction(getW(background, 'themeTint'));
	const shade = themeByteToFraction(getW(background, 'themeShade'));
	if (tint !== undefined) reference.tint = tint;
	if (shade !== undefined) reference.shade = shade;
	return reference;
}

/** The page colour of `w:document/w:background`, as uppercase hex without `#`. */
export function parsePageBackground(
	root: XmlElement | null | undefined,
	theme?: ThemeCatalog,
): string | undefined {
	const reference = parsePageBackgroundTheme(root);
	const resolved = theme && reference && resolveThemeColorReference(reference, theme);
	if (resolved) return resolved.replace(/^#/, '').toUpperCase();
	const color = getW(first(root, 'background'), 'color');
	return color && HEX.test(color) ? color.toUpperCase() : undefined;
}

/**
 * The page colour to paint, as uppercase hex without `#`: a theme page colour follows the
 * document's current theme (a Design tab change repaints it), otherwise the literal colour.
 */
export function displayedPageColor(model: PageColorModel): string | undefined {
	if (!model.pageColor) return undefined;
	const resolved =
		model.pageColorTheme &&
		model.theme &&
		resolveThemeColorReference(model.pageColorTheme, model.theme);
	const color = resolved ? resolved.replace(/^#/, '').toUpperCase() : model.pageColor;
	// The colour goes into a style, and a document that others edit can hold anything here.
	return HEX.test(color) ? color : undefined;
}

/**
 * The theme reference to save with the page colour. A caller that sets a new literal `pageColor`
 * but leaves the loaded `pageColorTheme` (one that does not resolve to the new colour) saves the
 * literal; a reference that is new, or still resolves to the colour, is kept. The cached colour
 * of a kept reference is refreshed with the others after a theme change.
 */
export function savedPageColorTheme(
	model: PageColorModel,
	base: PageColorModel | undefined,
): ThemeColorReference | undefined {
	const reference = model.pageColorTheme;
	if (!reference || !model.pageColor) return undefined;
	const loaded = JSON.stringify(reference) === JSON.stringify(base?.pageColorTheme ?? null);
	if (!loaded || model.pageColor === base?.pageColor) return reference;
	const resolved = model.theme && resolveThemeColorReference(reference, model.theme);
	return resolved?.replace(/^#/, '').toUpperCase() === model.pageColor.toUpperCase()
		? reference
		: undefined;
}

/** Whether the page colour or its theme reference differs from `base`'s, so it must be written. */
export function pageColorChanged(model: PageColorModel, base: PageColorModel | undefined): boolean {
	return (
		model.pageColor !== base?.pageColor ||
		JSON.stringify(model.pageColorTheme ?? null) !== JSON.stringify(base?.pageColorTheme ?? null)
	);
}

const themeByte = (fraction: number | undefined) =>
	fraction === undefined ? undefined : fractionToThemeByte(fraction).toUpperCase();

const sameTheme = (element: XmlElement, theme: ThemeColorReference | undefined): boolean =>
	getW(element, 'themeColor') === theme?.token &&
	getW(element, 'themeTint')?.toUpperCase() === themeByte(theme?.tint) &&
	getW(element, 'themeShade')?.toUpperCase() === themeByte(theme?.shade);

/**
 * Sets or clears an explicitly changed page colour. The caller skips unchanged model colours.
 * A literal replaces theme attributes even when its RGB matches the source's cached value; a theme
 * colour is written as Word writes it, the cached `w:color` with `w:themeColor` and its tint or
 * shade byte (ECMA-376 17.2.1).
 */
export function applyPageBackground(
	doc: XmlDocument,
	color: string | undefined,
	theme?: ThemeColorReference,
): void {
	const root = doc.documentElement as XmlElement;
	const existing = first(root, 'background');
	const hex = color?.replace(/^#/, '').toUpperCase() ?? '';
	if (!HEX.test(hex)) {
		if (existing) root.removeChild(existing);
		return;
	}
	if (existing && sameTheme(existing, theme) && getW(existing, 'color')?.toUpperCase() === hex)
		return;
	const element = makeW(doc, 'background');
	element.setAttributeNS(WORD_NS, 'w:color', hex);
	if (theme) {
		element.setAttributeNS(WORD_NS, 'w:themeColor', theme.token);
		if (theme.tint !== undefined)
			element.setAttributeNS(WORD_NS, 'w:themeTint', fractionToThemeByte(theme.tint));
		if (theme.shade !== undefined)
			element.setAttributeNS(WORD_NS, 'w:themeShade', fractionToThemeByte(theme.shade));
	}
	if (existing) root.replaceChild(element, existing);
	else root.insertBefore(element, children(root, 'body')[0] ?? null);
}
