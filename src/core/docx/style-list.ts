import type { StyleMetadata } from './style-metadata';

/**
 * The name Word shows for a style in its lists: the name, then its aliases (`Heading 1,H1`).
 * Built-in styles keep lower-case names in the file (`heading 1`, `toc 1`) that Word shows
 * capitalised (`Heading 1`, `TOC 1`).
 */
export function styleDisplayName(
	style: Pick<StyleMetadata, 'id' | 'name' | 'aliases' | 'customStyle'>,
): string {
	const name = builtinUiName(style.name || style.id, style.customStyle);
	return style.aliases ? `${name},${style.aliases}` : name;
}

/** Whether Word lists a defined style in the Styles pane, Apply Styles and the gallery. */
export function isListedStyle(style: Pick<StyleMetadata, 'hidden' | 'semiHidden'>): boolean {
	return !style.hidden && !style.semiHidden;
}

/**
 * Word's recommended order (Word 16 COM `Style.Priority` is `w:uiPriority` + 1): by priority, a
 * defined style without `w:uiPriority` counting as 0, then by name.
 */
export function compareStylePriority(
	a: Pick<StyleMetadata, 'id' | 'name' | 'uiPriority'>,
	b: Pick<StyleMetadata, 'id' | 'name' | 'uiPriority'>,
): number {
	return (
		(a.uiPriority ?? 0) - (b.uiPriority ?? 0) ||
		(a.name || a.id).localeCompare(b.name || b.id, undefined, { sensitivity: 'base' })
	);
}

/**
 * The styles Word lists, in its recommended order: hidden and semi-hidden styles are left out
 * (Word 16 keeps a semi-hidden style out even when the document uses it; `unhideWhenUsed`
 * unhides it only when the user applies it).
 */
export function listedStyles<T extends StyleMetadata>(styles: Iterable<T>): T[] {
	return [...styles].filter(isListedStyle).sort(compareStylePriority);
}

/**
 * Whether Word's Styles gallery shows the style: listed and marked `w:qFormat`. A document
 * whose styles mark none (not saved by Word) has no gallery marking, so every listed style counts.
 */
export function isGalleryStyle(
	style: Pick<StyleMetadata, 'hidden' | 'semiHidden' | 'quickFormat'>,
	marked: boolean,
): boolean {
	return isListedStyle(style) && (!marked || style.quickFormat === true);
}

const BUILTIN_STYLE_UI_NAMES: ReadonlyMap<string, string> = new Map([
	['annotation text', 'Comment Text'],
	['annotation reference', 'Comment Reference'],
	['annotation subject', 'Comment Subject'],
	['macro', 'Macro Text'],
	['table of authorities', 'Table of Authorities'],
	['table of figures', 'Table of Figures'],
	['toa heading', 'TOA Heading'],
]);

function builtinUiName(name: string, custom: boolean | undefined): string {
	if (custom) return name;
	const uiName = BUILTIN_STYLE_UI_NAMES.get(name.toLowerCase());
	if (uiName) return uiName;
	if (!/^[a-z]/.test(name)) return name;
	return name.replace(/^toc\b/, 'TOC').replace(/\b[a-z]/g, (letter) => letter.toUpperCase());
}
