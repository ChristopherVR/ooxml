// Word 2010 text effects in run properties (`w14:*`, MS-DOCX), read bounded; `write-text-effects.ts` writes them.
// The model holds what the editor draws and changes; everything else an effect has (a dash, a join,
// a skew) stays in its element, which a change of size edits in place.
import { WORD_2010_NS } from './ligatures';
import type { TextRun } from './model';
import { parseInteger, parseOnOff } from './simple-types';
import { readWordArtFill, wholeGradient } from '../drawingml/word-art-gradient';
import { first } from '../xml/index';
import { elements, type XmlElement } from './xml';

export const MAX_STYLISTIC_SET = 20;

type Modifier = 'alpha' | 'tint' | 'shade' | `${'hue' | 'sat' | 'lum'}${'' | 'Mod' | 'Off'}`;
/** The colour modifiers `w14` allows, as DrawingML names them. */
export const EFFECT_COLOR_MODIFIER = /^(alpha|tint|shade|(hue|sat|lum)(Mod|Off)?)$/;

/**
 * The colour of an effect: an RGB value or a theme colour. Its modifiers are in 1000ths of a
 * percent and apply in the order of the object's keys, as in the file. `alpha` is the TRANSPARENCY
 * here: Word 16 saves a shadow 60 % transparent as 60000 (DrawingML's own `a:alpha` is opacity).
 */
export type TextEffectColor = { srgb?: string; scheme?: string } & { [K in Modifier]?: number };
export interface Effect {
	color?: TextEffectColor;
	none?: true;
	custom?: true;
}
export type Values = Record<string, string | number>;

export const child = (parent: XmlElement, name: string) => first(parent, name, WORD_2010_NS);
const attribute = (node: XmlElement | undefined, name = 'val') =>
	node?.getAttributeNS(WORD_2010_NS, name) ?? '';
export const clamp = (value: number, min: number, max: number) =>
	Math.min(max, Math.max(min, value));
/** A measure attribute, bounded; `missing` when absent or not an integer. */
const measure = (node: XmlElement, name: string, missing = 0, max = 20_802_600, min = 0) =>
	clamp(parseInteger(attribute(node, name)) ?? missing, min, max);
/** A `w14` on-off value; present without a value, or with one that is not valid, is on. */
const onOff = (node: XmlElement) => parseOnOff(attribute(node) || undefined) ?? true;
/** Word draws nothing at a scale of 0, and takes a missing scale as 0. */
const unscaled = (node: XmlElement): Effect =>
	+attribute(node, 'sx') && +attribute(node, 'sy') ? {} : { none: true };

/** `{ color }` of the first colour inside `parent`, or nothing. */
function colored(parent: XmlElement): Effect {
	const node = child(parent, 'srgbClr') ?? child(parent, 'schemeClr');
	const value = attribute(node);
	const srgb = node?.localName === 'srgbClr';
	if (!node || !(srgb ? /^[0-9a-f]{6}$/i : /^\w+$/).test(value)) return {};
	const color: Values = { [srgb ? 'srgb' : 'scheme']: value };
	for (const modifier of elements(node)) {
		const name = modifier.localName;
		if (EFFECT_COLOR_MODIFIER.test(name) && attribute(modifier))
			color[name] = measure(modifier, 'val', 0, name === 'alpha' ? 1e5 : 1e6, -1e6);
	}
	return { color };
}

/** The fill of an outline or of the text: a solid colour, none, or one the model cannot hold. */
function painted(node: XmlElement): Effect {
	const solid = child(node, 'solidFill');
	if (child(node, 'noFill') && !solid) return { none: true };
	const paint = solid && colored(solid);
	return paint?.color ? paint : { custom: true };
}

/** Reads the `w14` text effects of `props` onto `result`. */
export function parseTextEffects(props: XmlElement, result: Partial<TextRun>): void {
	const shadow = child(props, 'shadow');
	if (shadow)
		result.textShadow = {
			blurRad: measure(shadow, 'blurRad'),
			dist: measure(shadow, 'dist'),
			dir: measure(shadow, 'dir', 0, 21_600_000),
			...unscaled(shadow),
			...colored(shadow),
		};
	const glow = child(props, 'glow');
	if (glow) result.textGlow = { rad: measure(glow, 'rad'), ...colored(glow) };
	const reflection = child(props, 'reflection');
	if (reflection)
		result.textReflection = {
			blurRad: measure(reflection, 'blurRad'),
			dist: measure(reflection, 'dist'),
			endPos: measure(reflection, 'endPos', 1e5, 1e5),
			sy: measure(reflection, 'sy', 1e5, 1e6, -1e6),
			...unscaled(reflection),
		};
	const outline = child(props, 'textOutline');
	if (outline) result.textOutline = { widthEmu: measure(outline, 'w', 9525), ...painted(outline) };
	const fill = child(props, 'textFill');
	if (fill) {
		result.textFill = painted(fill);
		const gradient = result.textFill.custom && wholeGradient(readWordArtFill(fill, WORD_2010_NS));
		if (gradient) result.textFill.gradient = gradient;
	}
	const sets = child(props, 'stylisticSets');
	const items = (sets ? elements(sets) : [])
		.filter((item) => item.localName === 'styleSet')
		.slice(0, MAX_STYLISTIC_SET)
		.map((item) => ({ id: measure(item, 'id', 0, MAX_STYLISTIC_SET), on: onOff(item) }))
		.filter((set) => set.id);
	if (items.length) result.stylisticSets = items;
	const alternates = child(props, 'cntxtAlts');
	if (alternates) result.contextualAlternates = onOff(alternates);
}
