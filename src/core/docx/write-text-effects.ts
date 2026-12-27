// Writes the Word 2010 text effects of run properties (`w14:*`) in Word's order. Apart from their
// reader (`text-effects.ts`), so that opening a document does not load the DrawingML writer.
import { keepGradientFrame, wordArtFillElement } from '../drawingml/word-art-write';
import { first } from '../xml/index';
import { declareIgnorableExtension, WORD_2010_NS } from './ligatures';
import type { TextRun } from './model';
import { child, clamp, parseTextEffects, type Effect, type Values } from './text-effects';
import { elements, WORD_NS, type XmlDocument, type XmlElement } from './xml';

/** The theme colours `w14` allows (`ST_SchemeColorVal`). */
const SCHEME_COLOR = /^((bg|tx|lt|dk)[12]|accent[1-6]|hlink|folHlink|phClr)$/;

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

/**
 * Writes the `w14` properties that changed, in Word's order; its other ones stay. The effects of
 * `run` are ones `checkedTextEffects` let through.
 */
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
				String(typeof value === 'number' ? Math.round(value) : value),
			);
	};
	const make = (name: string, attributes: Values, ...children: (XmlElement | undefined)[]) => {
		const node = doc.createElementNS(WORD_2010_NS, `${prefix}:${name}`);
		set(node, attributes);
		for (const item of children) if (item) node.appendChild(item);
		return node;
	};
	const colour = ({ color = {} }: Effect) => {
		const { srgb, scheme = '', ...modifiers } = color;
		if (!srgb && !SCHEME_COLOR.test(scheme)) return undefined;
		// A transparency below zero is one the schema refuses.
		const parts = Object.entries(modifiers).map(([name, val]) =>
			make(name, { val: name === 'alpha' ? clamp(val, 0, 1e5) : val }),
		);
		return make(srgb ? 'srgbClr' : 'schemeClr', { val: srgb ?? scheme }, ...parts);
	};
	for (const [name, key] of FIELDS) {
		if (!key || !changed(key)) continue;
		const value = run[key];
		const old = child(props, name);
		const { color, none, custom, gradient, widthEmu, ...sizes } = (value ?? {}) as Effect &
			Pick<NonNullable<TextRun['textFill']>, 'gradient'> &
			Values;
		if (widthEmu !== undefined) sizes.w = widthEmu;
		// Declared only when something is written: a run without effects stays as it was.
		if (value !== undefined) prefix ||= declareIgnorableExtension(doc, WORD_2010_NS, 'w14');
		const was = prior[key] as Effect | undefined;
		const turned =
			!!gradient && JSON.stringify(gradient) !== JSON.stringify(prior.textFill?.gradient);
		// The same effect at another size, or one the model cannot hold: the element stays.
		if (value && old?.prefix && !turned && (custom || (NEW[name] && !none && !was?.none))) {
			const holder = name === 'textOutline' ? child(old, 'solidFill') : old;
			const shown = holder && (child(holder, 'srgbClr') ?? child(holder, 'schemeClr'));
			const same = custom || JSON.stringify(was?.color) === JSON.stringify(color);
			const next = same ? undefined : colour(value as Effect);
			if (same || (shown && next)) {
				// Another colour alone leaves its dash, its join and where it lies.
				if (shown && next) holder.replaceChild(next, shown);
				set(old, sizes);
				continue;
			}
		}
		for (let node = old; node; node = child(props, name)) props.removeChild(node);
		if (value === undefined || (custom && !gradient)) continue;
		const effect = value as Effect;
		if (typeof value !== 'object')
			props.appendChild(make(name, { val: typeof value === 'string' ? value : +value }));
		else if (key === 'stylisticSets')
			props.appendChild(
				make(
					name,
					{},
					...run.stylisticSets!.map(({ id, on }) => make('styleSet', { id, val: +on })),
				),
			);
		else if (/^text/.test(name)) {
			const paint = none
				? make('noFill', {})
				: gradient
					? wordArtFillElement(doc, { fill: gradient.end, gradient }, WORD_2010_NS, 'w14')
					: make('solidFill', {}, colour(effect));
			keepGradientFrame(paint, old && child(old, 'gradFill'));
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
		props.insertBefore(node, change ?? null);
}
