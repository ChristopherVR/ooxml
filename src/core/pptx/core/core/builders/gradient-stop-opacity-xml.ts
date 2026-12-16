/**
 * A gradient stop's opacity on the colour the gradient writer saves for it.
 *
 * A loaded stop keeps its colour as a typed theme ref or as its preserved
 * colour XML, both read with the alpha the file had. An opacity edited after
 * load (the stop's `opacity`) must win over that alpha, or the edit is lost on
 * save; an unchanged opacity leaves the colour exactly as authored.
 *
 * @module gradient-stop-opacity-xml
 */
import type { PptxThemeColorRef, XmlObject } from '../../types';

const ALPHA_KEYS = new Set(['a:alpha', 'a:alphaMod', 'a:alphaOff']);
const clampUnit = (value: number): number => Math.max(0, Math.min(1, value));

/** A theme stop's ref carrying the stop's opacity as its `alpha`. */
export function refWithStopOpacity(
	ref: PptxThemeColorRef,
	opacity: number | undefined,
): PptxThemeColorRef {
	if (typeof opacity !== 'number' || !Number.isFinite(opacity)) {
		return ref;
	}
	const wanted = clampUnit(opacity);
	if (Math.abs((ref.alpha ?? 1) - wanted) < 1e-6) {
		return ref;
	}
	const { alpha: _alpha, ...rest } = ref;
	return wanted < 1 ? { ...rest, alpha: wanted } : rest;
}

/**
 * A preserved colour choice (`{ 'a:srgbClr': {...} }`) carrying the stop's
 * opacity: its alpha transforms are replaced by one `a:alpha` (none when
 * opaque) when the opacity differs from what the XML declares.
 */
export function colorXmlWithStopOpacity(
	colorXml: XmlObject,
	opacity: number | undefined,
	declaredOpacity: (colorXml: XmlObject) => number | undefined,
): XmlObject {
	if (typeof opacity !== 'number' || !Number.isFinite(opacity)) {
		return colorXml;
	}
	const wanted = clampUnit(opacity);
	if (Math.abs((declaredOpacity(colorXml) ?? 1) - wanted) < 1e-4) {
		return colorXml;
	}
	const out: XmlObject = {};
	for (const [key, value] of Object.entries(colorXml)) {
		if (!value || typeof value !== 'object' || Array.isArray(value)) {
			out[key] = value;
			continue;
		}
		const node: XmlObject = {};
		for (const [child, childValue] of Object.entries(value as XmlObject)) {
			if (!ALPHA_KEYS.has(child)) {
				node[child] = childValue;
			}
		}
		if (wanted < 1) {
			node['a:alpha'] = { '@_val': String(Math.round(wanted * 100000)) };
		}
		out[key] = node;
	}
	return out;
}
