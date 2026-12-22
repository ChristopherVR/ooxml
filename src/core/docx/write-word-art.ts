import {
	WORD_ART_FONT,
	WORD_ART_OUTLINE_EMU,
	WORD_ART_SIZE_PT,
	normalizeWordArtColor,
	wordArtRgb,
	type WordArtStyle,
} from '../drawingml/word-art';
import {
	dropColorChanges,
	wordArtFillElement,
	wordArtGlowElement,
	wordArtReflectionElement,
	wordArtShadowElement,
} from '../drawingml/word-art-write';
import { elements, first } from '../xml/index';
import { WORD_2010, wordThemeColorName } from './word-art';
import { makeNS, makeW, WORD_NS, type XmlDocument, type XmlElement } from './xml';

/** The run properties WordArt is written with; `readWordArtStyle` reads them back. */
export function wordArtRunProperties(doc: XmlDocument, style: WordArtStyle): XmlElement {
	const props = makeW(doc, 'rPr');
	const wordProp = (name: string, attributes: Record<string, string> = {}) => {
		const node = makeW(doc, name);
		for (const [attribute, value] of Object.entries(attributes))
			node.setAttributeNS(node.namespaceURI, `w:${attribute}`, value);
		props.appendChild(node);
	};
	const extension = (name: string) => makeNS(doc, WORD_2010, `w14:${name}`);
	const solid = (color: string) => {
		const fill = extension('solidFill');
		const rgb = extension('srgbClr');
		rgb.setAttributeNS(WORD_2010, 'w14:val', color);
		fill.appendChild(rgb);
		return fill;
	};
	wordProp('rFonts', { ascii: WORD_ART_FONT, hAnsi: WORD_ART_FONT });
	wordProp('b');
	const fill = wordArtRgb(style.fill) ?? '26374A';
	const reference = style.gradient ? undefined : normalizeWordArtColor(style.fillColor);
	const token =
		reference?.kind === 'scheme' &&
		!reference.transforms.length &&
		wordThemeColorName(reference.value);
	wordProp('color', { val: fill, ...(token && { themeColor: token }) });
	wordProp('sz', { val: String(WORD_ART_SIZE_PT * 2) });
	const stroke = wordArtRgb(style.outline);
	const shadow = wordArtRgb(style.shadow);
	if (shadow) props.appendChild(wordArtShadowElement(doc, shadow, WORD_2010, 'w14'));
	if (style.glow) props.appendChild(wordArtGlowElement(doc, style.glow, WORD_2010, 'w14'));
	if (style.reflection)
		props.appendChild(wordArtReflectionElement(doc, style.reflection, WORD_2010, 'w14'));
	if (stroke) {
		const outline = extension('textOutline');
		outline.setAttributeNS(WORD_2010, 'w14:w', String(WORD_ART_OUTLINE_EMU));
		outline.appendChild(solid(stroke));
		props.appendChild(outline);
	}
	const textFill = extension('textFill');
	textFill.appendChild(wordArtFillElement(doc, style, WORD_2010, 'w14'));
	props.appendChild(textFill);
	return props;
}

/** The parts of a style and the `w14` element each is kept in, in the order Word writes them. */
const PARTS: readonly (readonly [name: string, ...keys: (keyof WordArtStyle)[]])[] = [
	['glow', 'glow'],
	['shadow', 'shadow'],
	['reflection', 'reflection'],
	['textOutline', 'outline'],
	['textFill', 'fill', 'fillColor', 'gradient'],
];

/**
 * Changes in `props` what differs between two styles. The font, the size, an outline or shadow the
 * style does not name (a theme colour, say) and every other property stay, and so do the width and
 * place of an outline or shadow that only changes its colour.
 */
export function patchWordArtRun(
	doc: XmlDocument,
	props: XmlElement,
	style: WordArtStyle,
	prior: WordArtStyle,
): void {
	const fresh = wordArtRunProperties(doc, style);
	for (const [index, [name, ...keys]] of PARTS.entries()) {
		if (keys.every((key) => JSON.stringify(style[key]) === JSON.stringify(prior[key]))) continue;
		const old = first(props, name, WORD_2010);
		const next = first(fresh, name, WORD_2010);
		if (old && next && (name === 'textOutline' || name === 'shadow')) {
			const color = (node: XmlElement) =>
				first(name === 'shadow' ? node : first(node, 'solidFill', WORD_2010), 'srgbClr', WORD_2010);
			const value = color(next)?.getAttributeNS(WORD_2010, 'val');
			const kept = color(old);
			if (kept && value) {
				kept.setAttributeNS(WORD_2010, 'w14:val', value);
				dropColorChanges(kept);
				continue;
			}
		}
		const later = new Set(PARTS.slice(index + 1).map(([after]) => after));
		if (next) {
			const after = elements(props).find(
				(node) =>
					node !== old &&
					(node.namespaceURI === WORD_2010
						? later.has(node.localName) || !PARTS.some(([part]) => part === node.localName)
						: node.localName === 'rPrChange'),
			);
			props.insertBefore(next, after ?? null);
		}
		if (old) props.removeChild(old);
		if (name !== 'textFill') continue;
		const color = first(props, 'color', WORD_NS);
		const plain = first(fresh, 'color', WORD_NS);
		if (color && plain) props.replaceChild(plain, color);
	}
}
