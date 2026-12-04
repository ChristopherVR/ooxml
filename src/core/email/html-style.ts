// The style of a mail body's elements: browser defaults, presentational attributes (`bgcolor`,
// `align`, `<font>`), `<style>` rules with simple selectors (`p`, `.MsoNormal`, `p.MsoNormal`,
// `#id`) and inline `style`, in CSS cascade order. Selectors with combinators or pseudo-classes
// other than `:link` / `:visited` are not matched, and `@media` blocks are skipped.

import { parseDeclarations, readStyleRules } from '../text/css-rules';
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
}

/** Bounds for hostile style sheets. */
export const MAX_CSS_RULES = 2000;
const MAX_SELECTORS = 4000;
const MAX_CLASSES = 16;

const declarationList = (map: Map<string, string>): Declarations =>
	[...map].map(([name, value]) => [name, value.replace(/\s*!important\s*$/i, '')]);

/** The rules of the `<style>` blocks of `html`, indexed by tag, class and id. */
export function readEmailStyleSheet(html: string, maxRules = MAX_CSS_RULES): EmailStyleSheet {
	const sheet: EmailStyleSheet = { byKey: new Map(), universal: [], skipped: 0 };
	let order = 0;
	let selectors = 0;
	for (const rule of readStyleRules(html, maxRules)) {
		if (rule.selector.startsWith('@')) continue;
		const declarations = declarationList(rule.declarations);
		if (!declarations.length) continue;
		for (const text of rule.selector.split(',')) {
			if (++selectors > MAX_SELECTORS) return sheet;
			const parsed = simpleSelector(text.trim());
			if (!parsed) {
				sheet.skipped++;
				continue;
			}
			const entry: SheetRule = { ...parsed, order: order++, declarations };
			const key = entry.id ? `#${entry.id}` : entry.classes[0] ? `.${entry.classes[0]}` : entry.tag;
			if (!key) sheet.universal.push(entry);
			else {
				const list = sheet.byKey.get(key) ?? [];
				list.push(entry);
				sheet.byKey.set(key, list);
			}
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

/** Rules of `sheet` that match `element`, in cascade order. */
function matchingRules(sheet: EmailStyleSheet, element: HtmlElement): SheetRule[] {
	if (!sheet.byKey.size && !sheet.universal.length) return [];
	const classes = (element.attrs.get('class') ?? '')
		.split(/\s+/)
		.filter(Boolean)
		.slice(0, MAX_CLASSES);
	const id = element.attrs.get('id');
	const keys = [element.name, ...classes.map((name) => `.${name}`), ...(id ? [`#${id}`] : [])];
	const found = new Set<SheetRule>();
	for (const key of keys)
		for (const rule of sheet.byKey.get(key) ?? [])
			if (
				(!rule.tag || rule.tag === element.name) &&
				(!rule.id || rule.id === id) &&
				rule.classes.every((name) => classes.includes(name))
			)
				found.add(rule);
	for (const rule of sheet.universal) found.add(rule);
	return [...found].sort((a, b) => a.specificity - b.specificity || a.order - b.order);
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
	const bgcolor = attrs.get('bgcolor');
	if (bgcolor) out.push(['background-color', bgcolor]);
	if (name === 'body' && attrs.get('text')) out.push(['color', attrs.get('text')!]);
	const align = attrs.get('align')?.toLowerCase();
	if (align && name === 'table') {
		if (align === 'center') out.push(['margin-left', 'auto'], ['margin-right', 'auto']);
		else if (align === 'right') out.push(['margin-left', 'auto']);
	} else if (align && name !== 'img' && /^(left|center|right|justify|middle)$/.test(align))
		out.push(['text-align', align === 'middle' ? 'center' : align]);
	const valign = attrs.get('valign');
	if (valign) out.push(['vertical-align', valign]);
	const width = attrs.get('width');
	if (width && /^(table|td|th|img|hr|div|col)$/.test(name)) out.push(['width', pixels(width)]);
	const height = attrs.get('height');
	if (height && /^(td|th|tr|img)$/.test(name)) out.push(['height', pixels(height)]);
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
		...matchingRules(sheet, element).flatMap((rule) => rule.declarations),
		...(inline ? declarationList(parseDeclarations(inline)) : []),
	];
}
