import {
	WORD_ART_FONT,
	WORD_ART_OUTLINE_EMU,
	WORD_ART_SIZE_PT,
	wordArtRgb,
	normalizeWordArtColor,
	readWordArtFill,
	readWordArtWarp,
	wordArtPaintEquals,
	type WordArtStyle,
	type WordArtText,
} from '../drawingml/word-art';
import {
	applyWordArtWarp,
	dropColorChanges,
	wordArtFillElement,
	wordArtShadowElement,
} from '../drawingml/word-art-write';
import { officeWordArtColor } from '../drawingml/word-art-office-color';
import { isOwnWordArtOutline, isOwnWordArtShadow } from '../drawingml/word-art-source';
import { NS, buildXml, elements, first, parseXml, type XmlElement } from '../xml/index';
import type { DrawingAnchor } from './model';
import type { ShapeNode } from './model-shapes';
import { escapeAttr, escapeText } from './write/xml-out';

/** The text of WordArt, with the font and layout of `previous` when it has any. */
export function wordArtBody(
	{ text, style }: WordArtText,
	previous?: ShapeNode['text'],
): NonNullable<ShapeNode['text']> {
	const solid = style.gradient ? undefined : normalizeWordArtColor(style.fillColor);
	const color = solid ?? { kind: 'srgb' as const, value: style.fill, transforms: [] };
	const paragraph = previous?.paragraphs[0];
	const look = paragraph?.runs[0] ?? {
		sizePt: WORD_ART_SIZE_PT,
		bold: true,
		typeface: WORD_ART_FONT,
	};
	return {
		...(previous ?? { anchor: 'ctr' }),
		text,
		paragraphs: [{ ...(paragraph ?? { align: 'ctr' }), runs: [{ ...look, text, color }] }],
	};
}

export function wordArtShape(value: WordArtText, anchor: DrawingAnchor): ShapeNode {
	return {
		kind: 'shape',
		name: 'WordArt',
		textBox: true,
		wordArt: value.style,
		frame: { x: 0, y: 0, width: anchor.ext?.cx ?? 0, height: anchor.ext?.cy ?? 0 },
		geometry: 'rect',
		fill: { kind: 'none' },
		text: wordArtBody(value),
	};
}

/** Whether a run has the font, size and effects `wordArtShapeXml` writes, and nothing else. */
function isOwnRun(props: XmlElement | undefined): boolean {
	const line = first(props, 'ln', NS.a);
	const effects = first(props, 'effectLst', NS.a);
	return (
		props !== undefined &&
		props.getAttribute('sz') === String(WORD_ART_SIZE_PT * 100) &&
		/^(?:1|true)$/.test(props.getAttribute('b') ?? '') &&
		first(props, 'latin', NS.a)?.getAttribute('typeface') === WORD_ART_FONT &&
		!first(props, 'effectDag', NS.a) &&
		isOwnWordArtOutline(line, NS.a) &&
		(!effects || elements(effects).every((node) => node.localName === 'outerShdw')) &&
		isOwnWordArtShadow(first(effects, 'outerShdw', NS.a), NS.a)
	);
}

/** The simple native WordArt shape written here. Other shapes keep their source markup. */
export function readWordArtShape(body: XmlElement | undefined): ShapeNode['wordArt'] {
	const a = (node: XmlElement | undefined, local: string) => first(node, local, NS.a);
	const bodyProperties = a(body, 'bodyPr');
	if (bodyProperties?.getAttribute('fromWordArt') !== '1') return undefined;
	if (!body) return undefined;
	const paragraphs = elements(body).filter(
		(item) => item.namespaceURI === NS.a && item.localName === 'p',
	);
	const paragraph = paragraphs.length === 1 ? paragraphs[0] : undefined;
	// The text of a line break or a field is not the run's, which is all that is written.
	if (!paragraph || a(paragraph, 'br') || a(paragraph, 'fld')) return undefined;
	const runs = elements(paragraph).filter(
		(item) => item.namespaceURI === NS.a && item.localName === 'r',
	);
	const run = runs.length === 1 ? runs[0] : undefined;
	const props = a(run, 'rPr');
	const rgb = (parent: XmlElement | undefined) =>
		wordArtRgb(a(a(parent, 'solidFill'), 'srgbClr')?.getAttribute('val'));
	const paint = readWordArtFill(props, NS.a, officeWordArtColor);
	const line = a(props, 'ln');
	const outline = rgb(line);
	const shadow = wordArtRgb(
		a(a(a(props, 'effectLst'), 'outerShdw'), 'srgbClr')?.getAttribute('val'),
	);
	const centred = a(paragraph, 'pPr')?.getAttribute('algn') === 'ctr';
	// In another font, size or place, or with other effects, it is WordArt of Office.
	if (!centred || !isOwnRun(props)) return undefined;
	const warp = readWordArtWarp(bodyProperties);
	return paint && (!line || outline)
		? {
				...paint,
				...(outline ? { outline } : {}),
				...(shadow ? { shadow } : {}),
				...(warp ? { warp } : {}),
			}
		: undefined;
}

export function wordArtShapeXml(node: ShapeNode, id: number): string {
	const outline = wordArtRgb(node.wordArt?.outline);
	const stroke = outline
		? `<a:ln w="${WORD_ART_OUTLINE_EMU}"><a:solidFill><a:srgbClr val="${outline}"/></a:solidFill></a:ln>`
		: '';
	const { width, height } = node.frame;
	const doc = parseXml(`<a:bodyPr xmlns:a="${NS.a}" fromWordArt="1" anchor="ctr"/>`);
	const fill = buildXml(wordArtFillElement(doc, node.wordArt ?? { fill: '26374A' }, NS.a, 'a'));
	applyWordArtWarp(doc.documentElement!, node.wordArt?.warp);
	const shadow = wordArtRgb(node.wordArt?.shadow);
	const effect = shadow
		? `<a:effectLst>${buildXml(wordArtShadowElement(doc, shadow, NS.a, 'a'))}</a:effectLst>`
		: '';
	return (
		`<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${escapeAttr(node.name ?? 'WordArt')}"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>` +
		`<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${Math.round(width)}" cy="${Math.round(height)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></xdr:spPr>` +
		`<xdr:txBody>${buildXml(doc.documentElement!)}<a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="${WORD_ART_SIZE_PT * 100}" b="1">${stroke}${fill}${effect}<a:latin typeface="${WORD_ART_FONT}"/></a:rPr><a:t>${escapeText(node.text?.text ?? '')}</a:t></a:r></a:p></xdr:txBody></xdr:sp>`
	);
}

/** The fill of a style without its effects. */
const fillOf = ({ fill, fillColor, gradient }: WordArtStyle): WordArtStyle => ({
	fill,
	...(fillColor && { fillColor }),
	...(gradient && { gradient }),
});

/**
 * Edits the styled run while retaining the drawing's identity, anchor and extensions. Only what
 * differs from the source is written, so its font, size, outline width and other effects stay.
 */
export function patchWordArtShape(xml: string, node: ShapeNode): string {
	const doc = parseXml(xml);
	const root = doc.documentElement;
	const shape =
		root.localName === 'sp' && root.namespaceURI === NS.xdr ? root : first(root, 'sp', NS.xdr);
	const body = first(shape, 'txBody', NS.xdr);
	const run = first(first(body, 'p', NS.a), 'r', NS.a);
	const text = first(run, 't', NS.a);
	const props = first(run, 'rPr', NS.a);
	const fill = first(props, 'solidFill', NS.a) ?? first(props, 'gradFill', NS.a);
	const line = first(props, 'ln', NS.a);
	if (!text || !props || !fill || !node.wordArt) return xml;
	const prior = readWordArtShape(body);
	const bodyProperties = first(body, 'bodyPr', NS.a);
	if (bodyProperties) applyWordArtWarp(bodyProperties, node.wordArt.warp);
	text.textContent = node.text?.text ?? '';
	if (!prior || !wordArtPaintEquals(fillOf(node.wordArt), fillOf(prior)))
		props.replaceChild(wordArtFillElement(doc, node.wordArt, NS.a, 'a'), fill);
	const outline = node.wordArt.outline;
	if (prior && outline === prior.outline) {
		// The line stays as it is.
	} else if (outline) {
		const next = line ?? doc.createElementNS(NS.a, 'a:ln');
		if (!line) {
			props.insertBefore(next, props.firstChild);
			next.setAttribute('w', String(WORD_ART_OUTLINE_EMU));
		}
		let stroke = first(first(next, 'solidFill', NS.a), 'srgbClr', NS.a);
		if (!stroke) {
			const fill = doc.createElementNS(NS.a, 'a:solidFill');
			stroke = doc.createElementNS(NS.a, 'a:srgbClr');
			fill.appendChild(stroke);
			next.appendChild(fill);
		}
		stroke.setAttribute('val', outline);
		dropColorChanges(stroke);
	} else if (line) {
		props.removeChild(line);
	}
	const effects = first(props, 'effectLst', NS.a);
	const oldShadow = first(effects, 'outerShdw', NS.a);
	const nextShadow = wordArtRgb(node.wordArt.shadow);
	const oldColor = wordArtRgb(first(oldShadow, 'srgbClr', NS.a)?.getAttribute('val'));
	if (nextShadow !== oldColor) {
		const color = first(oldShadow, 'srgbClr', NS.a);
		if (nextShadow && color) {
			color.setAttribute('val', nextShadow);
			dropColorChanges(color);
		} else if (nextShadow) {
			const list = effects ?? doc.createElementNS(NS.a, 'a:effectLst');
			const before = (parent: XmlElement, names: string) =>
				elements(parent).find((item) => names.split(' ').includes(item.localName)) ?? null;
			if (!effects)
				props.insertBefore(
					list,
					before(
						props,
						'highlight uLnTx uLn uFillTx uFill latin ea cs sym hlinkClick hlinkMouseOver rtl extLst',
					),
				);
			if (oldShadow) list.removeChild(oldShadow);
			list.insertBefore(
				wordArtShadowElement(doc, nextShadow, NS.a, 'a'),
				before(list, 'prstShdw reflection softEdge'),
			);
		} else if (oldShadow) effects?.removeChild(oldShadow);
	}
	return buildXml(doc.documentElement ?? doc);
}
