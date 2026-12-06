import type JSZip from 'jszip';
import { buildXml, parseXml, type XmlElement } from '../xml/index';
import { isStThemeColor } from './generated/wml-simple-types';
import { parseTintShade } from './simple-types';
import { resolveThemeColorReference } from './theme-color';
import type { ThemeCatalog } from './theme-model';
import { WORD_NS } from './xml';

/** The WordprocessingML parts of a package: every `word/` XML part but the theme's own. */
const WORD_PART = /^word\/(?!theme\/)[^/]*(?:\/[^/]*)?\.xml$/i;

/** One theme reference of an element: its token, tint and shade attributes and its cache. */
const REFERENCES = [
	{ theme: 'themeFill', tint: 'themeFillTint', shade: 'themeFillShade', cache: 'fill' },
	{ theme: 'themeColor', tint: 'themeTint', shade: 'themeShade', cache: 'color' },
] as const;

function refresh(element: XmlElement, theme: ThemeCatalog): boolean {
	let changed = false;
	for (const reference of REFERENCES) {
		const token = element.getAttributeNS(WORD_NS, reference.theme);
		if (!isStThemeColor(token)) continue;
		const tint = parseTintShade(element.getAttributeNS(WORD_NS, reference.tint));
		const shade = parseTintShade(element.getAttributeNS(WORD_NS, reference.shade));
		const resolved = resolveThemeColorReference(
			{
				token,
				...(tint !== undefined ? { tint } : {}),
				...(shade !== undefined ? { shade } : {}),
			},
			theme,
		);
		if (!resolved) continue;
		// `w:color` keeps its colour in `w:val`; borders, underlines, shading and the page
		// background in `w:color` (or `w:fill`).
		const cache =
			reference.cache === 'color' && element.localName === 'color' ? 'val' : reference.cache;
		const value = resolved.replace(/^#/, '').toUpperCase();
		if (element.getAttributeNS(WORD_NS, cache) === value) continue;
		element.setAttributeNS(WORD_NS, `w:${cache}`, value);
		changed = true;
	}
	return changed;
}

/**
 * Rewrites the cached colour of every theme reference (`w:color/@w:val`, `w:shd/@w:fill`, border,
 * underline and page background `w:color`) in the package's WordprocessingML parts to its colour
 * in `theme`, as Word does when it saves after the document theme changed. Other readers paint
 * those caches; the references themselves are untouched. Parts without a change keep their bytes.
 */
export async function refreshThemeColorCaches(zip: JSZip, theme: ThemeCatalog): Promise<void> {
	for (const name of Object.keys(zip.files)) {
		if (!WORD_PART.test(name)) continue;
		const file = zip.file(name);
		if (!file) continue;
		const xml = await file.async('string');
		if (!/:theme(?:Color|Fill)=/.test(xml)) continue;
		const doc = parseXml(xml);
		let changed = false;
		for (const element of Array.from(doc.getElementsByTagNameNS(WORD_NS, '*')))
			if (refresh(element, theme)) changed = true;
		if (changed) zip.file(name, buildXml(doc));
	}
}
