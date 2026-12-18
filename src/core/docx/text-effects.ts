// Word 2010 text effects in run properties (`w14:*`, MS-DOCX), read bounded and written in order.
import { declareIgnorableExtension, WORD_2010_NS } from './ligatures';
import type { TextRun } from './model';
import { parseInteger, parseOnOff } from './simple-types';
import { first } from '../xml/index';
import { elements, type XmlDocument, type XmlElement } from './xml';

export const MAX_STYLISTIC_SET = 20;

/** The colour of an effect: an RGB value or a theme colour, with the modifiers Word writes. */
export interface TextEffectColor {
	srgb?: string;
	scheme?: string;
	/** Percent of 1000, 0 to 100000: opacity. */
	alpha?: number;
	lumMod?: number;
	lumOff?: number;
}

const MODIFIERS = 'lumMod lumOff alpha'.split(' ') as ('lumMod' | 'lumOff' | 'alpha')[];
/** The order Word writes the `w14` run properties in. */
const W14_ORDER =
	'glow shadow reflection textOutline textFill scene3d props3d ligatures numForm numSpacing stylisticSets cntxtAlts'.split(
		' ',
	);
/** A `w14` on-off value; present without a value, or with one that is not valid, is on. */
const onOff = (node: XmlElement) => parseOnOff(node.getAttributeNS(WORD_2010_NS, 'val')) ?? true;
const clamp = (value: number, min: number, max: number) => Math.min(max, Math.max(min, value));
const child = (parent: XmlElement, name: string) => first(parent, name, WORD_2010_NS);

/** A measure attribute, bounded; `fallback` when absent or not an integer. */
function measure(node: XmlElement, name: string, fallback: number, min = 0, max = 20_802_600) {
	const value = parseInteger(node.getAttributeNS(WORD_2010_NS, name));
	return value === undefined ? fallback : clamp(value, min, max);
}

/** `{ color }` of the first colour inside `parent`, or nothing. */
function colored(parent: XmlElement): { color?: TextEffectColor } {
	const node = child(parent, 'srgbClr') ?? child(parent, 'schemeClr');
	const value = node?.getAttributeNS(WORD_2010_NS, 'val') ?? '';
	const srgb = node?.localName === 'srgbClr';
	if (!node || !(srgb ? /^[0-9a-f]{6}$/i : /^\w+$/).test(value)) return {};
	const color: TextEffectColor = srgb ? { srgb: value } : { scheme: value };
	for (const modifier of elements(node)) {
		const name = modifier.localName as (typeof MODIFIERS)[number];
		if (MODIFIERS.includes(name)) color[name] = measure(modifier, 'val', 100000);
	}
	return { color };
}

/** The fill of an outline or of the text: a solid colour, none, or one the model cannot hold. */
function parsePaint(node: XmlElement): { color?: TextEffectColor; none?: true; custom?: true } {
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
			blurRad: measure(shadow, 'blurRad', 0),
			dist: measure(shadow, 'dist', 0),
			dir: measure(shadow, 'dir', 0, 0, 21_600_000),
			...colored(shadow),
		};
	const glow = child(props, 'glow');
	if (glow) result.textGlow = { rad: measure(glow, 'rad', 0), ...colored(glow) };
	const reflection = child(props, 'reflection');
	if (reflection)
		// DrawingML defaults: no blur or distance, visible to the end, unscaled.
		result.textReflection = {
			blurRad: measure(reflection, 'blurRad', 0),
			dist: measure(reflection, 'dist', 0),
			endPos: measure(reflection, 'endPos', 100000, 0, 100000),
			sy: measure(reflection, 'sy', 100000, -1_000_000, 1_000_000),
		};
	const outline = child(props, 'textOutline');
	if (outline)
		result.textOutline = { widthEmu: measure(outline, 'w', 9525), ...parsePaint(outline) };
	const fill = child(props, 'textFill');
	if (fill) result.textFill = parsePaint(fill);
	const sets = child(props, 'stylisticSets');
	const items = (sets ? elements(sets) : []).filter((item) => item.localName === 'styleSet');
	const parsed = items
		.slice(0, MAX_STYLISTIC_SET)
		.map((item) => ({ id: measure(item, 'id', 0, 0, MAX_STYLISTIC_SET), on: onOff(item) }))
		.filter((set) => set.id);
	if (parsed.length) result.stylisticSets = parsed;
	const alternates = child(props, 'cntxtAlts');
	if (alternates) result.contextualAlternates = onOff(alternates);
}

/** The run properties of this module, each with the `w14` element it is written as. */
const ELEMENT_OF = {
	textShadow: 'shadow',
	textGlow: 'glow',
	textReflection: 'reflection',
	textOutline: 'textOutline',
	textFill: 'textFill',
	stylisticSets: 'stylisticSets',
	contextualAlternates: 'cntxtAlts',
} as const satisfies Partial<Record<keyof TextRun, string>>;
type EffectKey = keyof typeof ELEMENT_OF;
export const TEXT_EFFECT_KEYS = Object.keys(ELEMENT_OF) as EffectKey[];

/** An element to write: its name, attributes and children. */
type Tree = [string, Record<string, string | number>, ...(Tree | undefined)[]];
const build = (doc: XmlDocument, prefix: string, [name, attributes, ...children]: Tree) => {
	const node = doc.createElementNS(WORD_2010_NS, `${prefix}:${name}`);
	for (const [key, value] of Object.entries(attributes))
		node.setAttributeNS(WORD_2010_NS, `${prefix}:${key}`, String(value));
	for (const child of children) if (child) node.appendChild(build(doc, prefix, child));
	return node;
};

/** A number written to a file stays inside what Word accepts (a scale may be negative). */
const bounded = (value: number) => clamp(Math.round(value), -1_000_000, 21_600_000);

const colorTree = (color: TextEffectColor | undefined): Tree | undefined => {
	const val = color?.srgb ?? color?.scheme;
	return color && val
		? [
				color.srgb ? 'srgbClr' : 'schemeClr',
				{ val },
				...MODIFIERS.filter((name) => color[name] !== undefined).map((name): Tree => [
					name,
					{ val: bounded(color[name]!) },
				]),
			]
		: undefined;
};

/** What Word writes with each effect whatever its values. */
const FIXED: Record<string, Record<string, string | number>> = {
	textShadow: { algn: 'tl' },
	textReflection: { stA: 52000, endA: 300, dir: 5400000, algn: 'bl' },
};

function tree(key: EffectKey, run: TextRun): Tree | undefined {
	const name = ELEMENT_OF[key];
	const value = run[key];
	if (key === 'contextualAlternates') return [name, { val: run.contextualAlternates ? 1 : 0 }];
	if (!value || (key === 'stylisticSets' && !run.stylisticSets!.length)) return undefined;
	if (key === 'stylisticSets')
		return [
			name,
			{},
			...run
				.stylisticSets!.slice(0, MAX_STYLISTIC_SET)
				.filter((set) => set.id >= 1 && set.id <= MAX_STYLISTIC_SET)
				.map((set): Tree => ['styleSet', { id: set.id, val: set.on ? 1 : 0 }]),
		];
	const { color, widthEmu, none, custom, ...numbers } = value as {
		color?: TextEffectColor;
		none?: true;
		custom?: true;
		widthEmu?: number;
	} & Record<string, number>;
	if (custom) return undefined;
	const attributes = { ...FIXED[key] };
	for (const [field, number] of Object.entries(numbers)) attributes[field] = bounded(number);
	if (widthEmu !== undefined) attributes.w = bounded(widthEmu);
	const paint = key === 'textOutline' || key === 'textFill';
	return [
		name,
		attributes,
		paint ? (none ? ['noFill', {}] : ['solidFill', {}, colorTree(color)]) : colorTree(color),
	];
}

/** Writes the effects that changed, in Word's order; other `w14` elements stay. */
export function writeTextEffects(
	doc: XmlDocument,
	props: XmlElement,
	run: TextRun,
	changed: (key: keyof TextRun) => boolean,
): void {
	const keys = TEXT_EFFECT_KEYS.filter((key) => changed(key));
	if (!keys.length) return;
	for (const key of keys)
		for (let old; (old = child(props, ELEMENT_OF[key]));) props.removeChild(old);
	// Declare the namespace only when something is written: a run without effects stays as it was.
	let prefix: string | undefined;
	for (const key of keys) {
		if (run[key] === undefined) continue;
		prefix ??= declareIgnorableExtension(doc, WORD_2010_NS, 'w14');
		const node = tree(key, run);
		if (node) props.appendChild(build(doc, prefix, node));
	}
	if (!prefix) return;
	const rank = (node: XmlElement) => (W14_ORDER.indexOf(node.localName) + 99) % 99;
	for (const node of elements(props)
		.filter((item) => item.namespaceURI === WORD_2010_NS)
		.sort((a, b) => rank(a) - rank(b)))
		props.appendChild(node);
}
