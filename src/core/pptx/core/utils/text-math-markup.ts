/**
 * An equation in the text of a shape is an extension of DrawingML: `a14:m`, which holds `m:oMath` or
 * `m:oMathPara` ([MS-ODRAWXML] 2.2.5 and 2.3.1.11). The schema of a paragraph (`CT_TextParagraph`)
 * has no place for it, so Markup Compatibility (ISO/IEC 29500-3) has to allow it: the whole shape is
 * the `mc:Choice` of an `mc:AlternateContent`, or the part says that the namespace can be ignored.
 *
 * @module utils/text-math-markup
 */
import { withDrawingFormat } from '../../../math/drawing-format';
import { ommlToFileTree } from '../../../math/omml-file-tree';
import type { XmlObject } from '../types';
import { WELL_KNOWN_NAMESPACES } from './xml-namespace-declarations';

/** What `textMathMarkup` made: an older picture of such an equation shows another one. */
const written = new WeakSet<object>();

/** The font of every equation; PowerPoint writes it on each of its runs. */
const MATH_FONT = { '@_typeface': 'Cambria Math' };
/** What comes after the Latin font in run properties (ECMA-376 Part 1, 21.1.2.3.9). */
const AFTER_FONT = /^a:(?:ea|cs|sym|hlink|rtl|extLst)/u;

/** `properties` of a run of text, for one of an equation. */
function mathRunProperties(properties: XmlObject): XmlObject {
	const entries = Object.entries(properties).filter(([key]) => key !== 'a:latin');
	const at = entries.findIndex(([key]) => AFTER_FONT.test(key));
	entries.splice(at < 0 ? entries.length : at, 0, ['a:latin', MATH_FONT]);
	return Object.fromEntries(entries) as XmlObject;
}

/**
 * `equation`, of which the file has no markup yet, as the child of a paragraph that says it. What
 * has no format in it gets `properties`, those of a run of text in its place.
 */
export function textMathMarkup(
	equation: Record<string, unknown>,
	properties?: XmlObject,
): XmlObject {
	if (equation['a14:m'] || equation['mc:AlternateContent']) return equation as XmlObject;
	const name = ['m:oMathPara', 'm:oMath'].find((key) => equation[key]);
	// An equation read from a bare `m:oMath` is what is in that element.
	const tree = name ? { [name]: equation[name] } : { 'm:oMath': equation };
	const math = ommlToFileTree(
		properties ? withDrawingFormat(tree, mathRunProperties(properties)) : tree,
	) as XmlObject;
	written.add(math);
	return { 'a14:m': math };
}

/** Whether `node` holds an equation that {@link textMathMarkup} wrote. */
export function hasWrittenMath(node: unknown): boolean {
	if (!node || typeof node !== 'object') return false;
	return written.has(node) || Object.values(node).some(hasWrittenMath);
}

const MC = WELL_KNOWN_NAMESPACES['mc']!;
const A14 = WELL_KNOWN_NAMESPACES['a14']!;

/** Whether an equation of `xml` is in no `mc:Choice`. */
function hasBareTextMath(xml: string): boolean {
	let choices = 0;
	for (const [tag, end, name] of xml.matchAll(
		/<(\/?)(mc:Choice|a14:m)(?=[\s/>])[^<>]{0,2048}>/gu,
	)) {
		if (name === 'a14:m') {
			if (!end && choices === 0) return true;
		} else if (!tag.endsWith('/>')) choices += end ? -1 : 1;
	}
	return false;
}

/**
 * The part `xml` with the namespace of its equations among those a reader may ignore, when one is
 * not in an `mc:AlternateContent`. Any other part is returned as it is.
 */
export function allowTextMath(xml: string): string {
	if (!xml.includes('<a14:m')) return xml;
	const start = xml.search(/<[A-Za-z_]/u);
	const end = xml.indexOf('>', start);
	let tag = xml.slice(start, end);
	// A fragment that goes into a part later says nothing for it.
	const isPart = xml.startsWith('<?xml') || /\sxmlns[:=]/u.test(tag);
	if (!isPart || !hasBareTextMath(xml)) return xml;
	/** False when the prefix means something else here. */
	const declare = (prefix: string, uri: string): boolean => {
		const declared = new RegExp(`\\sxmlns:${prefix}\\s*=\\s*["']([^"']*)["']`, 'u').exec(tag)?.[1];
		if (declared === undefined) tag = tag.replace(/^<[^\s/>]+/u, `$& xmlns:${prefix}="${uri}"`);
		return declared === undefined || declared === uri;
	};
	if (!declare('a14', A14) || !declare('mc', MC)) return xml;
	const ignorable = /\smc:Ignorable\s*=\s*["']([^"']*)["']/u.exec(tag);
	const names = ignorable?.[1]!.split(/\s+/u).filter(Boolean) ?? [];
	if (names.includes('a14')) return xml;
	const attribute = ` mc:Ignorable="${[...names, 'a14'].join(' ')}"`;
	const close = tag.endsWith('/') ? '/' : '';
	tag = ignorable
		? tag.replace(ignorable[0], () => attribute)
		: `${tag.slice(0, tag.length - close.length).trimEnd()}${attribute}${close}`;
	return `${xml.slice(0, start)}${tag}${xml.slice(end)}`;
}
