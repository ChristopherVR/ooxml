import {
	WORD_ART_FONT,
	WORD_ART_OUTLINE_EMU,
	WORD_ART_SIZE_PT,
	wordArtRgb,
	type WordArtStyle,
} from '../drawingml/word-art';
import {
	wordArtFillElement,
	wordArtGlowElement,
	wordArtReflectionElement,
	wordArtShadowElement,
} from '../drawingml/word-art-write';
import { WORD_2010 } from './word-art';
import { makeNS, makeW, type XmlDocument, type XmlElement } from './xml';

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
	wordProp('color', { val: fill });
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
