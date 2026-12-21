// Word 2010 text effects in run properties (`w14:*`, MS-DOCX), read bounded and written in order.
// The model holds what the editor draws and changes; everything else an effect has (a dash, a join,
// a skew) stays in its element, which a change of size edits in place.
import { declareIgnorableExtension, WORD_2010_NS } from './ligatures';
import type { TextRun } from './model';
import { parseInteger, parseOnOff } from './simple-types';
import { first } from '../xml/index';
import { elements, WORD_NS, type XmlDocument, type XmlElement } from './xml';

export const MAX_STYLISTIC_SET = 20;

type Modifier = 'alpha' | 'tint' | 'shade' | `${'hue' | 'sat' | 'lum'}${'' | 'Mod' | 'Off'}`;
/** The colour modifiers `w14` allows, as DrawingML names them. */
export const EFFECT_COLOR_MODIFIER = /^(alpha|tint|shade|(hue|sat|lum)(Mod|Off)?)$/;

/** The theme colours an effect can name (`ST_SchemeColorVal`). */
export const SCHEME_COLOR = /^(?:(?:bg|tx|lt|dk)[12]|accent[1-6]|hlink|folHlink|phClr)$/;

/**
 * The colour of an effect: an RGB value or a theme colour. Its modifiers are in 1000ths of a
 * percent and apply in the order of the object's keys, as in the file. `alpha` is the TRANSPARENCY
 * here: Word 16 saves a shadow 60 % transparent as 60000 (DrawingML's own `a:alpha` is opacity).
 */
export type TextEffectColor = { srgb?: string; scheme?: string } & { [K in Modifier]?: number };
interface Effect {
	color?: TextEffectColor;
	none?: true;
	custom?: true;
}
type Values = Record<string, string | number>;

const child = (parent: XmlElement, name: string) => first(parent, name, WORD_2010_NS);
const attribute = (node: XmlElement | undefined, name = 'val') =>
	node?.getAttributeNS(WORD_2010_NS, name) ?? '';
const clamp = (value: number, min: number, max: number) => Math.min(max, Math.max(min, value));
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
	if (!node || !(srgb ? /^[0-9a-f]{6}$/i : SCHEME_COLOR).test(value)) return {};
	const color: Values = { [srgb ? 'srgb' : 'scheme']: value };
	for (const modifier of elements(node)) {
		const name = modifier.localName;
		if (EFFECT_COLOR_MODIFIER.test(name) && attribute(modifier))
			color[name] = measure(modifier, 'val', 0, ...(name === 'alpha' ? [1e5, 0] : [1e6, -1e6]));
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
	if (fill) result.textFill = painted(fill);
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

/** The `w14` run properties and the run field each is, in the order Word writes them. */
const FIELDS: [name: string, key?: keyof TextRun][] = [
	['glow', 'textGlow'],
	['shadow', 'textShadow'],
	['reflection', 'textReflection'],
	['textOutline', 'textOutline'],
	['textFill', 'textFill'],
	['scene3d'],
	['props3d'],
	['ligatures', 'ligatures'],
	['numForm', 'numForm'],
	['numSpacing', 'numSpacing'],
	['stylisticSets', 'stylisticSets'],
	['cntxtAlts', 'contextualAlternates'],
];
/** What Word 16 writes with a new effect. A shadow or reflection without its scale is invisible. */
const SCALED = { sx: 1e5, sy: 1e5, kx: 0, ky: 0 };
const NEW: Record<string, Values> = {
	shadow: { blurRad: 0, dist: 0, dir: 0, ...SCALED, algn: 'tl' },
	reflection: {
		...{ blurRad: 0, stA: 52000, stPos: 0, endA: 300, endPos: 0, dist: 0 },
		...{ dir: 5400000, fadeDir: 5400000, ...SCALED, algn: 'bl' },
	},
	textOutline: { w: 9525, cap: 'rnd', cmpd: 'sng', algn: 'ctr' },
};

/** Writes the `w14` properties that changed, in Word's order; its other ones stay. */
export function writeTextEffects(
	doc: XmlDocument,
	props: XmlElement,
	run: Partial<TextRun>,
	changed: (key: keyof TextRun) => boolean,
): void {
	const prior: Partial<TextRun> = {};
	parseTextEffects(props, prior);
	let prefix = '';
	const set = (node: XmlElement, attributes: Values) => {
		for (const [name, value] of Object.entries(attributes))
			node.setAttributeNS(
				WORD_2010_NS,
				`${node.prefix}:${name}`,
				String(typeof value === 'number' ? Math.round(clamp(value, -1e6, 21_600_000)) : value),
			);
	};
	const make = (name: string, attributes: Values, ...children: (XmlElement | undefined)[]) => {
		const node = doc.createElementNS(WORD_2010_NS, `${prefix}:${name}`);
		set(node, attributes);
		for (const item of children) if (item) node.appendChild(item);
		return node;
	};
	const colour = ({ color }: Effect) => {
		const { srgb, scheme, ...modifiers } = color ?? {};
		const val = srgb ?? scheme;
		return val
			? make(
					srgb ? 'srgbClr' : 'schemeClr',
					{ val },
					// A collaborator's document can hold any key: one that is no modifier must not fail the save.
					...Object.entries(modifiers)
						.filter(([name, value]) => EFFECT_COLOR_MODIFIER.test(name) && Number.isFinite(value))
						.map(([name, value]) => make(name, { val: value })),
				)
			: undefined;
	};
	for (const [name, key] of FIELDS) {
		if (!key || !changed(key)) continue;
		const value = run[key];
		const old = child(props, name);
		const { color, none, custom, widthEmu, ...sizes } = (
			typeof value === 'object' ? value : {}
		) as Effect & Values;
		if (widthEmu !== undefined) sizes.w = widthEmu;
		// Declared only when something is written: a run without effects stays as it was.
		if (value !== undefined) prefix ||= declareIgnorableExtension(doc, WORD_2010_NS, 'w14');
		const was = prior[key] as Effect | undefined;
		// The same effect at another size, or one the model cannot hold: the element stays.
		if (value && old?.prefix && (custom || (NEW[name] && !none && !was?.none))) {
			if (custom || JSON.stringify(was?.color) === JSON.stringify(color)) {
				set(old, sizes);
				continue;
			}
		}
		for (let node = old; node; node = child(props, name)) props.removeChild(node);
		if (value === undefined || custom) continue;
		const effect = value as Effect;
		if (typeof value !== 'object')
			props.appendChild(make(name, { val: typeof value === 'string' ? value : +value }));
		else if (key === 'stylisticSets') {
			const sets = run
				.stylisticSets!.slice(0, MAX_STYLISTIC_SET)
				.filter(({ id }) => id >= 1 && id <= MAX_STYLISTIC_SET);
			if (sets.length)
				props.appendChild(
					make(name, {}, ...sets.map(({ id, on }) => make('styleSet', { id, val: +on }))),
				);
		} else if (/^text/.test(name)) {
			const paint = none ? make('noFill', {}) : make('solidFill', {}, colour(effect));
			const line =
				name === 'textOutline' ? [make('prstDash', { val: 'solid' }), make('round', {})] : [];
			props.appendChild(make(name, { ...NEW[name], ...sizes }, paint, ...line));
		} else {
			const attributes = { ...NEW[name], ...sizes };
			// As Word writes an effect of a style that is turned off on the text.
			if (none)
				for (const at of Object.keys(attributes)) attributes[at] = at === 'algn' ? 'none' : 0;
			props.appendChild(make(name, attributes, colour(effect)));
		}
	}
	if (!prefix) return;
	// The record of a tracked formatting change ends the properties (ECMA-376 `EG_RPrContent`).
	const change = first(props, 'rPrChange', WORD_NS);
	const rank = (node: XmlElement) =>
		(FIELDS.findIndex(([name]) => name === node.localName) + 99) % 99;
	for (const node of elements(props)
		.filter((item) => item.namespaceURI === WORD_2010_NS)
		.sort((a, b) => rank(a) - rank(b)))
		if (change) props.insertBefore(node, change);
		else props.appendChild(node);
}
