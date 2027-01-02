// The style of a mail body's elements: browser defaults, presentational attributes (`bgcolor`,
// `align`, `<font>`), `<style>` rules with simple selectors (`p`, `.MsoNormal`, `p.MsoNormal`,
// `#id`) and inline `style`, in CSS cascade order. Selectors with combinators or pseudo-classes
// other than `:link` / `:visited` are not matched, and `@media` blocks are skipped; a mask
// that one of them may change is left out (`unpainted`).

import { quotedCssUrl } from '../opc/quoted-css-url';
import { parseDeclarations, readNestedStyleRules, readStyleRules } from '../text/css-rules';
import { fontElementSize } from './css-values';
import type { HtmlElement } from './html-tree';

export type Declarations = [string, string][];

interface SheetRule {
	tag?: string;
	classes: string[];
	id?: string;
	specificity: number;
	order: number;
	declarations: Declarations;
}

export interface EmailStyleSheet {
	readonly byKey: Map<string, SheetRule[]>;
	readonly universal: SheetRule[];
	/** Rules (or selectors) that were not applied because they are not simple. */
	skipped: number;
	/** Whether one of them, or a rule in an `@media` block, may change how a part of a drawing looks. */
	unpainted: boolean;
	/** Set once a bound below dropped rules or stopped matching them. */
	limited: boolean;
	/** The sheet's declarations per element signature (tag, classes, id): simple selectors see nothing else. */
	readonly cascade: Map<string, Declarations>;
	/** Rule-against-element checks left before matching stops. */
	work: number;
}

/** Bounds for hostile style sheets. */
export const MAX_CSS_RULES = 2000;
const MAX_SELECTORS = 4000;
const MAX_CLASSES = 16;
/** Rules kept per tag, class or id, and selectors that match every element. */
const MAX_RULES_PER_KEY = 256;
const MAX_UNIVERSAL_RULES = 64;
/** Rule checks over the whole body; each distinct element signature is matched once. */
export const MAX_MATCH_WORK = 1_000_000;
/** Distinct element signatures remembered; past it an element's rules are matched afresh. */
const MAX_SIGNATURES = 4096;

/** Properties that only drawings have. */
const PAINTS = /^(?:fill|stroke|stop-|mask|clip-)/;
/** Properties that hide, move or colour a part of a drawing, and any other element. */
const SHOWS = /^(?:color|display|visibility|opacity|transform|filter|overflow)$/;
const DRAWN =
	/^(?:svg|g|use|symbol|mask|pattern|rect|circle|ellipse|line|polyline|polygon|path|text|tspan|image)$/i;

/** Whether a selector that is not simple can match a part of a drawing in a printed message. */
function reachesDrawings(selector: string): boolean {
	if (selector.includes('[')) return true;
	if (/:(?:hover|active|focus)/i.test(selector)) return false;
	const tag = /^[a-z][\w-]*/i.exec(selector.split(/[\s>+~]+/).at(-1) ?? '')?.[0];
	return !tag || DRAWN.test(tag);
}

/** Whether a rule that is not applied may change how a part of a drawing looks. */
const repaints = (names: readonly string[], selector: string): boolean =>
	names.some((name) => PAINTS.test(name)) ||
	(names.some((name) => SHOWS.test(name)) && reachesDrawings(selector));

/** A media query for what paper is not. */
const OFF_PAPER =
	/^(?:(?:only )?(?:screen|speech|tv|tty|handheld|projection|aural|braille|embossed)|not print)\b/i;

/** Whether a printed message never uses the rules in this block; the steps of an animation are none. */
const neverPrinted = (condition: string): boolean =>
	/^@(?:-\w+-)?keyframes\b/i.test(condition) ||
	(/^@media /i.test(condition) &&
		condition
			.slice('@media '.length)
			.split(',')
			.every((query) => OFF_PAPER.test(query.trim())));

/** Whether a rule inside another block (`@media`, `@supports`) may do so in a printed message. */
function nestedRulesRepaint(html: string, maxRules: number): boolean {
	const rules = readNestedStyleRules(html, maxRules);
	return (
		rules.length >= maxRules ||
		rules.some(
			({ selector, conditions, declarations }) =>
				!conditions.some(neverPrinted) &&
				selector.split(',').some((text) => repaints([...declarations.keys()], text.trim())),
		)
	);
}

const declarationList = (map: Map<string, string>): Declarations =>
	[...map].map(([name, value]) => [name, value.replace(/(?<!\s)\s*!important\s*$/i, '')]);

/** The rules of the `<style>` blocks of `html`, indexed by tag, class and id. */
export function readEmailStyleSheet(html: string, maxRules = MAX_CSS_RULES): EmailStyleSheet {
	const sheet: EmailStyleSheet = {
		byKey: new Map(),
		universal: [],
		skipped: 0,
		unpainted: nestedRulesRepaint(html, maxRules),
		limited: false,
		cascade: new Map(),
		work: MAX_MATCH_WORK,
	};
	let order = 0;
	let selectors = 0;
	const rules = readStyleRules(html, maxRules);
	// Rules past the bound are not read, and may be for a part of a drawing.
	if (rules.length >= maxRules) sheet.unpainted = true;
	for (const rule of rules) {
		if (rule.selector.startsWith('@')) continue;
		const declarations = declarationList(rule.declarations);
		if (!declarations.length) continue;
		for (const text of rule.selector.split(',')) {
			if (++selectors > MAX_SELECTORS) {
				sheet.limited = true;
				return sheet;
			}
			const parsed = simpleSelector(text.trim());
			if (!parsed) {
				sheet.skipped++;
				sheet.unpainted ||= repaints(
					declarations.map(([name]) => name),
					text.trim(),
				);
				continue;
			}
			const entry: SheetRule = { ...parsed, order: order++, declarations };
			const key = entry.id ? `#${entry.id}` : entry.classes[0] ? `.${entry.classes[0]}` : entry.tag;
			const list = key ? (sheet.byKey.get(key) ?? []) : sheet.universal;
			if (list.length >= (key ? MAX_RULES_PER_KEY : MAX_UNIVERSAL_RULES)) {
				sheet.limited = true;
				continue;
			}
			list.push(entry);
			if (key) sheet.byKey.set(key, list);
		}
	}
	return sheet;
}

function simpleSelector(text: string) {
	const match = /^(\*|[a-z][a-z0-9]{0,15})?((?:[.#][\w-]{1,64}){0,8})(?::link|:visited)?$/i.exec(
		text,
	);
	if (!match || !text) return undefined;
	const tag = match[1] && match[1] !== '*' ? match[1].toLowerCase() : undefined;
	const classes: string[] = [];
	let id: string | undefined;
	for (const part of match[2]!.match(/[.#][\w-]+/g) ?? []) {
		if (part[0] === '#') id = part.slice(1);
		else classes.push(part.slice(1));
	}
	const specificity = (id ? 100 : 0) + classes.length * 10 + (tag ? 1 : 0);
	return { ...(tag && { tag }), classes, ...(id && { id }), specificity };
}

/** The declarations of the rules of `sheet` that match `element`, in cascade order. */
export function sheetDeclarations(sheet: EmailStyleSheet, element: HtmlElement): Declarations {
	if (!sheet.byKey.size && !sheet.universal.length) return [];
	const classes = [
		...new Set((element.attrs.get('class') ?? '').split(/\s+/).filter(Boolean)),
	].slice(0, MAX_CLASSES);
	const id = element.attrs.get('id');
	const signature = `${element.name} ${[...classes].sort().join('.')} ${id ?? ''}`;
	const cached = sheet.cascade.get(signature);
	if (cached) return cached;
	const keys = [element.name, ...classes.map((name) => `.${name}`), ...(id ? [`#${id}`] : [])];
	const found = new Set<SheetRule>(sheet.universal);
	for (const key of keys)
		for (const rule of sheet.byKey.get(key) ?? []) {
			if (--sheet.work < 0) {
				sheet.limited = true;
				return [];
			}
			if (
				(!rule.tag || rule.tag === element.name) &&
				(!rule.id || rule.id === id) &&
				rule.classes.every((name) => classes.includes(name))
			)
				found.add(rule);
		}
	const ordered = [...found].sort((a, b) => a.specificity - b.specificity || a.order - b.order);
	const declarations = lastOfEach(ordered.flatMap((rule) => rule.declarations));
	if (sheet.cascade.size < MAX_SIGNATURES) sheet.cascade.set(signature, declarations);
	return declarations;
}

/**
 * `declarations` with each property kept only where it last appears. The last declaration
 * touching a property (itself or a shorthand) is kept, in the same order, so the computed
 * style is unchanged and the list is no longer than the number of distinct properties.
 */
function lastOfEach(declarations: Declarations): Declarations {
	const seen = new Set<string>();
	const out: Declarations = [];
	for (let index = declarations.length - 1; index >= 0; index--) {
		const entry = declarations[index]!;
		if (seen.has(entry[0])) continue;
		seen.add(entry[0]);
		out.push(entry);
	}
	return out.reverse();
}

const ITALIC = 'font-style:italic';
const UNDERLINE = 'text-decoration:underline';
const STRIKE = 'text-decoration:line-through';
const MONO = 'font-family:monospace';
const BOLD = 'font-weight:bold';
const LIST = 'margin:1em 0';

/** Browser defaults that matter for print. Link colour is Outlook's. */
const DEFAULTS: Readonly<Record<string, string>> = {
	b: BOLD,
	strong: BOLD,
	i: ITALIC,
	em: ITALIC,
	cite: ITALIC,
	var: ITALIC,
	dfn: ITALIC,
	address: ITALIC,
	u: UNDERLINE,
	ins: UNDERLINE,
	s: STRIKE,
	strike: STRIKE,
	del: STRIKE,
	code: MONO,
	tt: MONO,
	kbd: MONO,
	samp: MONO,
	pre: `${MONO};white-space:pre;margin:1em 0`,
	h1: `${BOLD};font-size:2em;margin:.67em 0`,
	h2: `${BOLD};font-size:1.5em;margin:.83em 0`,
	h3: `${BOLD};font-size:1.17em;margin:1em 0`,
	h4: `${BOLD};margin:1.33em 0`,
	h5: `${BOLD};font-size:.83em;margin:1.67em 0`,
	h6: `${BOLD};font-size:.67em;margin:2.33em 0`,
	p: 'margin:1em 0',
	blockquote: 'margin:1em 0 1em 30pt',
	ul: LIST,
	ol: LIST,
	dl: LIST,
	dd: 'margin-left:30pt',
	th: `${BOLD};text-align:center`,
	td: 'vertical-align:middle',
	center: 'text-align:center',
	small: 'font-size:smaller',
	big: 'font-size:larger',
	sub: 'font-size:smaller',
	sup: 'font-size:smaller',
	a: `${UNDERLINE};color:#0563C1`,
	figure: 'margin:1em 30pt',
};
const DEFAULT_DECLARATIONS = new Map(
	Object.entries(DEFAULTS).map(([name, css]) => [name, declarationList(parseDeclarations(css))]),
);

const pixels = (value: string): string =>
	/^\s*\d+(?:\.\d+)?\s*$/.test(value) ? `${value.trim()}px` : value;

/** The CSS an element's presentational attributes stand for. */
function presentational(element: HtmlElement): Declarations {
	const { name, attrs } = element;
	const out: Declarations = [];
	const dir = attrs.get('dir')?.trim().toLowerCase();
	// `auto` is no CSS value: the paragraph's own text decides.
	if (dir === 'ltr' || dir === 'rtl' || dir === 'auto') out.push(['direction', dir]);
	const bgcolor = attrs.get('bgcolor');
	if (bgcolor) out.push(['background-color', bgcolor]);
	const picture = attrs.get('background');
	if (picture && /^(body|table|td|th)$/.test(name))
		out.push(['background-image', quotedCssUrl(picture.trim())]);
	if (name === 'body' && attrs.get('text')) out.push(['color', attrs.get('text')!]);
	const align = attrs.get('align')?.toLowerCase();
	if (align && name === 'table') {
		// A table aligned left or right floats, as it does in a browser.
		if (align === 'center') out.push(['margin-left', 'auto'], ['margin-right', 'auto']);
		else if (align === 'right' || align === 'left') out.push(['float', align]);
	} else if (name === 'img') {
		if (align === 'left' || align === 'right') out.push(['float', align]);
		const hspace = attrs.get('hspace');
		const vspace = attrs.get('vspace');
		if (hspace) out.push(['margin-left', pixels(hspace)], ['margin-right', pixels(hspace)]);
		if (vspace) out.push(['margin-top', pixels(vspace)], ['margin-bottom', pixels(vspace)]);
	} else if (align && /^(left|center|right|justify|middle)$/.test(align))
		out.push(['text-align', align === 'middle' ? 'center' : align]);
	const valign = attrs.get('valign');
	if (valign) out.push(['vertical-align', valign]);
	const width = attrs.get('width');
	if (width && /^(table|td|th|img|svg|hr|div|col)$/.test(name)) out.push(['width', pixels(width)]);
	const height = attrs.get('height');
	if (height && /^(td|th|tr|img|svg)$/.test(name)) out.push(['height', pixels(height)]);
	if (name === 'table') {
		const border = Number(attrs.get('border') ?? '0');
		if (border > 0) out.push(['border', `${Math.min(border, 20)}px outset #808080`]);
	}
	if (name === 'font') {
		const color = attrs.get('color');
		if (color) out.push(['color', color]);
		const face = attrs.get('face');
		if (face) out.push(['font-family', face]);
		const size = fontElementSize(attrs.get('size'));
		if (size) out.push(['font-size', `${size}pt`]);
	}
	return out;
}

/**
 * Every declaration that applies to `element`, lowest priority first: browser defaults,
 * `extra` (what the enclosing table implies for a cell), presentational attributes, style sheet
 * rules by specificity and order, then the inline `style`.
 */
export function elementDeclarations(
	element: HtmlElement,
	sheet: EmailStyleSheet,
	extra: Declarations = [],
): Declarations {
	const inline = element.attrs.get('style');
	return [
		...(DEFAULT_DECLARATIONS.get(element.name) ?? []),
		...extra,
		...presentational(element),
		...sheetDeclarations(sheet, element),
		...(inline ? declarationList(parseDeclarations(inline)) : []),
	];
}
