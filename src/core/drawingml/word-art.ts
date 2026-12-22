import { NS, first, type XmlDocument, type XmlElement } from '../xml/index';
import { parseDrawingTextWarp } from './read-text-body';
import { writeDrawingTextWarp } from './write-text-body';
import type { DrawingTextWarp } from './text-model';
import { wordArtRgb, type WordArtGradient } from './word-art-gradient';

export * from './word-art-gradient';

/** Glow effect on WordArt text (`w14:glow` / `a:glow`). */
export interface WordArtGlow {
	/** OOXML sRGB hex (`RRGGBB`). */
	color: string;
	/** Glow radius in EMU (`rad`). */
	radiusEmu: number;
	/** Opacity in OOXML 1/100000 units (default 40000). */
	opacity?: number;
}

/** Reflection effect on WordArt text (`w14:reflection` / `a:reflection`). */
export interface WordArtReflection {
	/** Blur radius in EMU (`blurRad`). */
	blurRadiusEmu?: number;
	/** Starting opacity in 1/100000 units (`stA`, default 50000). */
	startOpacity?: number;
	/** Ending opacity in 1/100000 units (`endA`, default 0). */
	endOpacity?: number;
	/** Distance below text in EMU (`dist`, default 0). */
	distanceEmu?: number;
	/** Vertical scale percentage in 1/100000 units (`sy`, default -100000). */
	scaleY?: number;
}

/** Text effects shared by editable WordArt in Word and Excel. Colors are OOXML sRGB. */
export interface WordArtStyle {
	fill: string;
	gradient?: WordArtGradient;
	outline?: string;
	shadow?: string;
	glow?: WordArtGlow;
	reflection?: WordArtReflection;
	warp?: DrawingTextWarp;
}

export interface WordArtText {
	text: string;
	style: WordArtStyle;
}

export const WORD_ART_FONT = 'Arial';
export const WORD_ART_SIZE_PT = 30;
export const WORD_ART_OUTLINE_EMU = 12700;
export const WORD_ART_SHADOW = { blurRad: 25400, dist: 38100, dir: 2700000, opacity: 55000 };

export const wordArtPaintEquals = (a: WordArtStyle, b: WordArtStyle): boolean =>
	a.fill === b.fill &&
	a.outline === b.outline &&
	a.shadow === b.shadow &&
	a.gradient?.end === b.gradient?.end &&
	a.gradient?.angle === b.gradient?.angle &&
	JSON.stringify(a.gradient?.stops) === JSON.stringify(b.gradient?.stops) &&
	JSON.stringify(a.glow) === JSON.stringify(b.glow) &&
	JSON.stringify(a.reflection) === JSON.stringify(b.reflection);

export function readWordArtWarp(body: XmlElement | undefined): DrawingTextWarp | undefined {
	const warp = parseDrawingTextWarp(first(body, 'prstTxWarp', NS.a));
	return warp?.preset === 'textNoShape' ? undefined : warp;
}

/** Changes only the preset and its guides, leaving body layout and other effects in place. */
export function applyWordArtWarp(body: XmlElement, warp: DrawingTextWarp | undefined): void {
	const previous = first(body, 'prstTxWarp', NS.a);
	if (JSON.stringify(readWordArtWarp(body)) === JSON.stringify(warp)) return;
	if (previous) body.removeChild(previous);
	if (!warp || !body.ownerDocument) return;
	body.insertBefore(writeDrawingTextWarp(body.ownerDocument, warp), body.firstChild);
}

export function wordArtShadowElement(
	doc: XmlDocument,
	color: string,
	namespace: string,
	prefix: 'a' | 'w14',
): XmlElement {
	const shadow = doc.createElementNS(namespace, prefix === 'a' ? 'a:outerShdw' : 'w14:shadow');
	const rgb = doc.createElementNS(namespace, `${prefix}:srgbClr`);
	const alpha = doc.createElementNS(namespace, `${prefix}:alpha`);
	const attr = (node: XmlElement, name: string, value: string | number) => {
		if (prefix === 'a') node.setAttribute(name, String(value));
		else node.setAttributeNS(namespace, `w14:${name}`, String(value));
	};
	const { blurRad, dist, dir, opacity } = WORD_ART_SHADOW;
	attr(shadow, 'blurRad', blurRad);
	attr(shadow, 'dist', dist);
	attr(shadow, 'dir', dir);
	attr(rgb, 'val', color);
	attr(alpha, 'val', opacity);
	rgb.appendChild(alpha);
	shadow.appendChild(rgb);
	return shadow;
}

/** Reads a `w14:glow` or `a:glow` element. */
export function readWordArtGlow(
	node: XmlElement | undefined,
	namespace: string,
): WordArtGlow | undefined {
	if (!node) return undefined;
	const attr = (el: XmlElement | undefined, name: string) =>
		namespace === NS.a ? el?.getAttribute(name) : el?.getAttributeNS(namespace, name);
	const rad = Number(attr(node, 'rad'));
	const rgbNode = first(node, 'srgbClr', namespace);
	const color = wordArtRgb(attr(rgbNode, 'val'));
	if (!color || !Number.isFinite(rad) || rad <= 0) return undefined;
	const alphaVal = Number(attr(first(rgbNode, 'alpha', namespace), 'val'));
	return {
		color,
		radiusEmu: rad,
		...(Number.isFinite(alphaVal) && alphaVal >= 0 ? { opacity: alphaVal } : {}),
	};
}

/** Reads a `w14:reflection` or `a:reflection` element. */
export function readWordArtReflection(
	node: XmlElement | undefined,
	namespace: string,
): WordArtReflection | undefined {
	if (!node) return undefined;
	const num = (name: string) => {
		const raw = namespace === NS.a ? node.getAttribute(name) : node.getAttributeNS(namespace, name);
		if (raw === null || raw === '') return undefined;
		const parsed = Number(raw);
		return Number.isFinite(parsed) ? parsed : undefined;
	};
	const blurRadiusEmu = num('blurRad');
	const startOpacity = num('stA');
	const endOpacity = num('endA');
	const distanceEmu = num('dist');
	const scaleY = num('sy');
	return {
		...(blurRadiusEmu !== undefined ? { blurRadiusEmu } : {}),
		...(startOpacity !== undefined ? { startOpacity } : {}),
		...(endOpacity !== undefined ? { endOpacity } : {}),
		...(distanceEmu !== undefined ? { distanceEmu } : {}),
		...(scaleY !== undefined ? { scaleY } : {}),
	};
}

export function wordArtGlowElement(
	doc: XmlDocument,
	glow: WordArtGlow,
	namespace: string,
	prefix: 'a' | 'w14',
): XmlElement {
	const node = doc.createElementNS(namespace, `${prefix}:glow`);
	const rgb = doc.createElementNS(namespace, `${prefix}:srgbClr`);
	const attr = (el: XmlElement, name: string, value: string | number) => {
		if (prefix === 'a') el.setAttribute(name, String(value));
		else el.setAttributeNS(namespace, `w14:${name}`, String(value));
	};
	attr(node, 'rad', Math.round(glow.radiusEmu));
	attr(rgb, 'val', wordArtRgb(glow.color) ?? '000000');
	if (glow.opacity !== undefined) {
		const alpha = doc.createElementNS(namespace, `${prefix}:alpha`);
		attr(alpha, 'val', Math.round(glow.opacity));
		rgb.appendChild(alpha);
	}
	node.appendChild(rgb);
	return node;
}

export function wordArtReflectionElement(
	doc: XmlDocument,
	reflection: WordArtReflection,
	namespace: string,
	prefix: 'a' | 'w14',
): XmlElement {
	const node = doc.createElementNS(namespace, `${prefix}:reflection`);
	const attr = (name: string, value: number | undefined) => {
		if (value === undefined) return;
		if (prefix === 'a') node.setAttribute(name, String(Math.round(value)));
		else node.setAttributeNS(namespace, `w14:${name}`, String(Math.round(value)));
	};
	attr('blurRad', reflection.blurRadiusEmu);
	attr('stA', reflection.startOpacity);
	attr('endA', reflection.endOpacity);
	attr('dist', reflection.distanceEmu);
	attr('sy', reflection.scaleY);
	return node;
}
