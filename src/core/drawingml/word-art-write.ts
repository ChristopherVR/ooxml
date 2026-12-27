// WordArt's fill, transform and effects as DrawingML (`a:`) or Word 2010 (`w14:`) elements.
import { NS, elements, first, type XmlDocument, type XmlElement } from '../xml/index';
import type { DrawingTextWarp } from './text-model';
import {
	readWordArtWarp,
	WORD_ART_REFLECTION_ATTRIBUTES,
	WORD_ART_SHADOW,
	wordArtRgb,
	type WordArtGlow,
	type WordArtReflection,
} from './word-art';
import {
	SIDES,
	wordArtColorIn,
	wordArtGradientStops,
	type GradientPaintSource,
} from './word-art-gradient';
import { writeDrawingTextWarp } from './write-text-body';

/** Takes the changes other than opacity off a colour that is given another value. */
export function dropColorChanges(color: XmlElement): void {
	for (const child of elements(color)) if (child.localName !== 'alpha') color.removeChild(child);
}

type Attributes = Record<string, string | number | undefined>;

/** Makes elements with their attributes: DrawingML's are unqualified, Word 2010's are not. */
const maker =
	(doc: XmlDocument, namespace: string, prefix: 'a' | 'w14') =>
	(name: string, attributes: Attributes, ...children: XmlElement[]): XmlElement => {
		const node = doc.createElementNS(namespace, `${prefix}:${name}`);
		for (const [key, value] of Object.entries(attributes)) {
			if (value === undefined) continue;
			const text = String(typeof value === 'number' ? Math.round(value) : value);
			if (prefix === 'a') node.setAttribute(key, text);
			else node.setAttributeNS(namespace, `w14:${key}`, text);
		}
		for (const child of children) node.appendChild(child);
		return node;
	};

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
	const make = maker(doc, namespace, prefix);
	const { opacity, ...place } = WORD_ART_SHADOW;
	const rgb = make('srgbClr', { val: color }, make('alpha', { val: opacity }));
	return make(prefix === 'a' ? 'outerShdw' : 'shadow', place, rgb);
}

export function wordArtGlowElement(
	doc: XmlDocument,
	{ color, opacity, radiusEmu }: WordArtGlow,
	namespace: string,
	prefix: 'a' | 'w14',
): XmlElement {
	const make = maker(doc, namespace, prefix);
	const alpha = opacity === undefined ? [] : [make('alpha', { val: opacity })];
	const rgb = make('srgbClr', { val: wordArtRgb(color) ?? '000000' }, ...alpha);
	return make('glow', { rad: radiusEmu }, rgb);
}

export function wordArtReflectionElement(
	doc: XmlDocument,
	reflection: WordArtReflection,
	namespace: string,
	prefix: 'a' | 'w14',
): XmlElement {
	const attributes = WORD_ART_REFLECTION_ATTRIBUTES.map(([key, name]) => [name, reflection[key]]);
	return maker(doc, namespace, prefix)('reflection', Object.fromEntries(attributes) as Attributes);
}

/** Keeps what a gradient has beside its stops and its line or path when it is written again. */
export function keepGradientFrame(next: XmlElement, old: XmlElement | undefined): void {
	if (next.localName !== 'gradFill' || !old) return;
	const copy = (from: XmlElement, to: XmlElement) => {
		for (const { name, namespaceURI, localName, value } of Array.from(from.attributes))
			if (!to.hasAttributeNS(namespaceURI, localName)) to.setAttributeNS(namespaceURI, name, value);
	};
	copy(old, next);
	for (const name of ['lin', 'tileRect', 'extLst']) {
		const [was, now] = [old, next].map((node) =>
			elements(node).find((child) => child.localName === name),
		);
		if (was && now) {
			// `scaled` is only there when it was.
			for (const { name: key, localName } of Array.from(now.attributes))
				if (localName === 'scaled') now.removeAttribute(key);
			copy(was, now);
		} else if (was && name !== 'lin') next.appendChild(was.cloneNode(true));
	}
}

export function wordArtFillElement(
	doc: XmlDocument,
	style: GradientPaintSource,
	namespace: string,
	prefix: 'a' | 'w14',
): XmlElement {
	const make = maker(doc, namespace, prefix);
	const { angle, stops, path, focus } = wordArtGradientStops(style);
	const nodes = stops.map(({ position, color }) => {
		const changes = wordArtColorIn(color, namespace).transforms.map(({ name, value }) =>
			make(name, { val: value }),
		);
		const name = color.kind === 'scheme' ? 'schemeClr' : 'srgbClr';
		const node = make(name, { val: color.value }, ...changes);
		return angle === undefined ? make('solidFill', {}, node) : make('gs', { pos: position }, node);
	});
	if (angle === undefined) return nodes[0]!;
	const rect =
		focus &&
		make('fillToRect', Object.fromEntries(SIDES.map((side, index) => [side, focus[index]])));
	const line = path
		? make('path', { path }, ...(rect ? [rect] : []))
		: make('lin', { ang: angle, scaled: '0' });
	return make('gradFill', {}, make('gsLst', {}, ...nodes), line);
}
