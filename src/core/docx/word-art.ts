import {
	WORD_ART_FONT,
	WORD_ART_SIZE_PT,
	wordArtRgb,
	normalizeWordArtColor,
	readWordArtFill,
	readWordArtGlow,
	readWordArtReflection,
	wordArtPaintEquals,
	readWordArtWarp,
	type WordArtStyle,
} from '../drawingml/word-art';
import {
	isOwnWordArtGlow,
	isOwnWordArtOutline,
	isOwnWordArtShadow,
} from '../drawingml/word-art-source';
import { wordArtColors } from '../drawingml/word-art-theme';
import { elements, first } from '../xml/index';
import type { XmlElement } from './xml';

export const WORD_2010 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const WORD_MAIN = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const WORD_PROPERTIES = new Set(['rFonts', 'b', 'bCs', 'color', 'sz', 'szCs', 'lang', 'noProof']);
const TEXT_EFFECTS = new Set(['shadow', 'glow', 'reflection', 'textOutline', 'textFill']);

const isCentred = (props: XmlElement | undefined): boolean =>
	first(props, 'jc', WORD_MAIN)?.getAttributeNS(WORD_MAIN, 'val') === 'center';

/** Paragraph properties that leave one line of WordArt as it is drawn, and stay through an edit. */
const PARAGRAPH_PROPERTIES = new Set(
	(
		'pStyle keepNext keepLines widowControl suppressLineNumbers suppressAutoHyphens spacing ' +
		'contextualSpacing jc rPr bidi snapToGrid adjustRightInd autoSpaceDE autoSpaceDN ' +
		'textAlignment outlineLvl'
	).split(' '),
);
const REVISIONS = ['ins', 'del', 'moveFrom', 'moveTo', 'rPrChange'];

/**
 * Whether WordArt with these paragraph properties can be edited: centred or without an alignment,
 * and with nothing a list, a frame or a tracked change needs. Word adds a style or spacing when it
 * saves a document of this editor.
 */
export const isWordArtParagraph = (props: XmlElement): boolean =>
	elements(props).every(
		(node) => node.namespaceURI === WORD_MAIN && PARAGRAPH_PROPERTIES.has(node.localName),
	) &&
	(!first(props, 'jc', WORD_MAIN) || isCentred(props)) &&
	!REVISIONS.some((name) => first(first(props, 'rPr', WORD_MAIN), name, WORD_MAIN));

/**
 * Whether every paragraph is centred and every run has the font, size and kinds of effects
 * `wordArtRunProperties` writes.
 */
function isOwnWordArt(box: XmlElement): boolean {
	const centred = Array.from(box.getElementsByTagNameNS(WORD_MAIN, 'p')).every((paragraph) =>
		isCentred(first(paragraph, 'pPr', WORD_MAIN)),
	);
	if (!centred) return false;
	return Array.from(box.getElementsByTagNameNS(WORD_MAIN, 'r')).every((run) => {
		const props = first(run, 'rPr', WORD_MAIN);
		const word = (name: string, attribute: string) =>
			first(props, name, WORD_MAIN)?.getAttributeNS(WORD_MAIN, attribute);
		const effect = (name: string) => first(props, name, WORD_2010);
		const bold = first(props, 'b', WORD_MAIN);
		return (
			props !== undefined &&
			elements(props).every((node) =>
				(node.namespaceURI === WORD_2010 ? TEXT_EFFECTS : WORD_PROPERTIES).has(node.localName),
			) &&
			word('rFonts', 'ascii') === WORD_ART_FONT &&
			word('rFonts', 'hAnsi') === WORD_ART_FONT &&
			word('sz', 'val') === String(WORD_ART_SIZE_PT * 2) &&
			bold !== undefined &&
			!/^(?:0|false|off)$/.test(word('b', 'val') ?? '') &&
			(effect('textFill') !== undefined || word('color', 'themeColor') !== undefined) &&
			isOwnWordArtOutline(effect('textOutline'), WORD_2010) &&
			isOwnWordArtShadow(effect('shadow'), WORD_2010) &&
			isOwnWordArtGlow(effect('glow'), WORD_2010)
		);
	});
}

/** The names WordprocessingML and DrawingML have for the same theme colours. */
const THEME_NAMES = [
	['background', 'bg'],
	['text', 'tx'],
	['dark', 'dk'],
	['light', 'lt'],
	['hyperlink', 'hlink'],
	['followedHyperlink', 'folHlink'],
	['accent', 'accent'],
] as const;
const rename = (name: string, from: 0 | 1): string => {
	const [, base = '', digit = ''] = /^([a-z]+)([1-6]?)$/i.exec(name) ?? [];
	const names = THEME_NAMES.find((pair) => pair[from] === base);
	return names ? names[from ? 0 : 1] + digit : '';
};
/** A `w:themeColor` value as DrawingML names it. */
export const schemeColorName = (token: string): string => rename(token, 0);
/** A DrawingML theme colour name as a `w:themeColor` value. */
export const wordThemeColorName = (scheme: string): string => rename(scheme, 1);

export function readWordArtStyle(box: XmlElement | undefined): WordArtStyle | undefined {
	if (!box) return undefined;
	const bodies = box.getElementsByTagNameNS(
		'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
		'bodyPr',
	);
	if (bodies[0]?.getAttribute('fromWordArt') !== '1') return undefined;
	const fills = Array.from(box.getElementsByTagNameNS(WORD_2010, 'textFill'));
	const colors = Array.from(box.getElementsByTagNameNS(WORD_MAIN, 'color'));
	const outlines = Array.from(box.getElementsByTagNameNS(WORD_2010, 'textOutline'));
	const shadows = Array.from(box.getElementsByTagNameNS(WORD_2010, 'shadow'));
	const glows = Array.from(box.getElementsByTagNameNS(WORD_2010, 'glow'));
	const reflections = Array.from(box.getElementsByTagNameNS(WORD_2010, 'reflection'));
	const rgb = (parent: XmlElement | undefined) =>
		wordArtRgb(
			parent?.getElementsByTagNameNS(WORD_2010, 'srgbClr')[0]?.getAttributeNS(WORD_2010, 'val'),
		);
	// Desktop Word drops a duplicate textFill when w:color already stores the same solid color.
	const plainRgb = (node: XmlElement | undefined) =>
		wordArtRgb(node?.getAttributeNS(WORD_MAIN, 'val'));
	const plain = plainRgb(colors[0]);
	const rgbOf = wordArtColors();
	/** The theme colour of a run whose fill Word left to `w:color`; one with a tint has no name here. */
	const themed = (node: XmlElement | undefined) => {
		const attribute = (name: string) => node?.getAttributeNS(WORD_MAIN, name) || undefined;
		const value = attribute('themeColor');
		return value && !attribute('themeTint') && !attribute('themeShade')
			? normalizeWordArtColor({ kind: 'scheme', value: schemeColorName(value), transforms: [] })
			: undefined;
	};
	const named = fills.length ? undefined : themed(colors[0]);
	const reference =
		named && colors.every((node) => themed(node)?.value === named.value) && isOwnWordArt(box)
			? named
			: undefined;
	const paint = fills.length
		? readWordArtFill(fills[0], WORD_2010, rgbOf)
		: plain
			? { fill: plain, ...(reference && { fillColor: reference }) }
			: undefined;
	const outline = rgb(outlines[0]);
	const shadow = rgb(shadows[0]);
	const glow = readWordArtGlow(glows[0], WORD_2010);
	const reflection = readWordArtReflection(reflections[0], WORD_2010);
	if (
		!paint ||
		fills.some((node) => {
			const item = readWordArtFill(node, WORD_2010, rgbOf);
			return !item || !wordArtPaintEquals(item, paint);
		}) ||
		(fills.length === 0 && colors.some((node) => plainRgb(node) !== paint.fill)) ||
		outlines.some((node) => rgb(node) !== outline) ||
		shadows.some((node) => rgb(node) !== shadow) ||
		glows.some(
			(node) => JSON.stringify(readWordArtGlow(node, WORD_2010)) !== JSON.stringify(glow),
		) ||
		reflections.some(
			(node) =>
				JSON.stringify(readWordArtReflection(node, WORD_2010)) !== JSON.stringify(reflection),
		)
	) {
		return undefined;
	}
	if (
		(paint.gradient?.stops || paint.gradient?.path || (fills.length && paint.fillColor)) &&
		!isOwnWordArt(box)
	)
		return undefined;
	const warp = readWordArtWarp(bodies[0]);
	return {
		...paint,
		...(outline ? { outline } : {}),
		...(shadow ? { shadow } : {}),
		...(glow ? { glow } : {}),
		...(reflection ? { reflection } : {}),
		...(warp ? { warp } : {}),
	};
}
