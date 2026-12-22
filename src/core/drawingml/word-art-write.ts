// WordArt's fill, transform and effects as DrawingML (`a:`) or Word 2010 (`w14:`) elements.
import { NS, first, type XmlDocument, type XmlElement } from '../xml/index';
import type { DrawingTextWarp } from './text-model';
import type { DrawingColor } from './types';
import {
	normalizeWordArtGradient,
	readWordArtWarp,
	WORD_ART_SHADOW,
	wordArtRgb,
	type WordArtGlow,
	type WordArtReflection,
} from './word-art';
import { wordArtGradientStops, type GradientPaintSource } from './word-art-gradient-paint';
import { writeDrawingTextWarp } from './write-text-body';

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

export function wordArtFillElement(
	doc: XmlDocument,
	style: GradientPaintSource,
	namespace: string,
	prefix: 'a' | 'w14',
): XmlElement {
	const make = (name: string, attrs: Record<string, string> = {}) => {
		const node = doc.createElementNS(namespace, `${prefix}:${name}`);
		for (const [key, value] of Object.entries(attrs)) {
			if (prefix === 'a') node.setAttribute(key, value);
			else node.setAttributeNS(namespace, `${prefix}:${key}`, value);
		}
		return node;
	};
	const paint = (color: DrawingColor) => {
		const node = make(color.kind === 'scheme' ? 'schemeClr' : 'srgbClr', { val: color.value });
		for (const { name, value } of color.transforms) node.appendChild(make(name, { val: value }));
		return node;
	};
	const gradient = normalizeWordArtGradient(style.gradient);
	const stops = wordArtGradientStops(style);
	if (!gradient) {
		const solid = make('solidFill');
		solid.appendChild(paint(stops[0]!.color));
		return solid;
	}
	const result = make('gradFill');
	const list = make('gsLst');
	for (const { position, color } of stops) {
		const stop = make('gs', { pos: String(position) });
		stop.appendChild(paint(color));
		list.appendChild(stop);
	}
	result.appendChild(list);
	result.appendChild(make('lin', { ang: String(gradient.angle), scaled: '0' }));
	return result;
}
