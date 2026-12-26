/**
 * The style sheet of clipboard HTML as far as it is about tables: the rules for their elements by
 * tag and class, what each declares that `table-css.ts` reads, and what the text of a cell takes.
 */
import { readStyleRules } from '../../text/css-rules';
import { parseDeclarations } from './css';
import type { Css } from './table-css-borders';

interface Rule {
	/** The last part of the selector, then the ones around it. */
	parts: readonly { tag: string; name: string }[];
	weight: number;
	css: Css;
}

/** An element around another one. */
export interface Around {
	name: string;
	/** Its classes, for rules such as `.report td`. */
	classes: readonly string[];
}

const TABLE_PARTS = new Set(['table', 'tr', 'td', 'th', 'col', 'thead', 'tbody', 'tfoot']);
/** More rules for tables than any program writes; the rest is not read. */
const MAX_RULES = 2000;
/** Different kinds of elements, by tag, class and what is around them, that rules are looked up for. */
const MAX_KINDS = 5000;
/** Longer names and values are not read: each could be repeated in every cell. */
const MAX_TEXT = 300;

function tableRules(html: string): Rule[] {
	const rules: Rule[] = [];
	for (const { selector, declarations } of readStyleRules(html, 20_000))
		for (const each of selector.split(',')) {
			const parts = each
				.trim()
				.split(/[ >]+/)
				.reverse()
				.map((part) => /^([a-z]*\d?)(?:\.([\w-]+))?$/i.exec(part))
				.map((match) => ({ tag: (match?.[1] ?? '').toLowerCase(), name: match?.[2] ?? '' }));
			// Whatever a selector asks beyond tags and classes is not understood: it matches nothing.
			if (parts.length > 4 || parts.some(({ tag, name }) => !tag && !name)) continue;
			if (parts[0]!.tag && !TABLE_PARTS.has(parts[0]!.tag)) continue;
			const weight = parts.reduce((sum, { tag, name }) => sum + (name ? 10 : 0) + (tag ? 1 : 0), 0);
			rules.push({ parts, weight, css: declarations });
			if (rules.length >= MAX_RULES) return rules;
		}
	return rules.sort((a, b) => a.weight - b.weight);
}

/** Text formatting that a cell of the page gives its text. */
const TEXT =
	/^(?:color|font(?:-(?:weight|style|size|family))?|text-decoration(?:-line)?|text-align)$/;

/** The properties that this and `table-css.ts` read. */
const READ_CSS =
	/^(?:border.*|padding.*|margin.*|background(?:-color)?|width|height|vertical-align|direction|writing-mode|layout-flow|table-layout|(?:page-)?break-inside|mso-(?:border.*|padding-alt|cellspacing|table-(?:dir|layout-alt|lspace)|height-rule|rotate|row-margin-(?:left|right)))$/;

/** Adds declarations over those there: `border` hides a `border-left` that stood before it. */
function declare(css: Map<string, string>, from: Css): void {
	for (const [property, value] of from) {
		if (value.length > MAX_TEXT || !(READ_CSS.test(property) || TEXT.test(property))) continue;
		css.delete(property);
		css.set(property, value.replace(/ ?!important$/i, ''));
	}
}

export class TableRules {
	private readonly rules: Rule[];
	private readonly resolved = new Map<string, Css>();

	constructor(html: string) {
		this.rules = tableRules(html);
	}

	/** The element's declarations: its rules in order of weight, then its own `style`. */
	cssOf(
		stack: readonly Around[],
		name: string,
		attrs: ReadonlyMap<string, string>,
	): Map<string, string> {
		const css = new Map(this.ruleCss(stack, name, classesOf(attrs)));
		declare(css, parseDeclarations(attrs.get('style')));
		return css;
	}

	/** What the style sheet says of such an element here, worked out once. */
	private ruleCss(stack: readonly Around[], name: string, classes: readonly string[]): Css {
		const around = stack.filter((entry) => entry.name !== 'div').slice(-6);
		const key = JSON.stringify([name, classes, around.map((entry) => [entry.name, entry.classes])]);
		const known = this.resolved.get(key);
		const css = new Map<string, string>();
		if (known || this.resolved.size >= MAX_KINDS) return known ?? css;
		const matches = (part: Rule['parts'][number], tag: string, own: readonly string[]) =>
			(!part.tag || part.tag === tag) && (!part.name || own.includes(part.name));
		for (const {
			parts: [last, ...outer],
			css: declared,
		} of this.rules) {
			let at = around.length;
			const inside = (part: Rule['parts'][number]) => {
				while (--at >= 0) if (matches(part, around[at]!.name, around[at]!.classes)) return true;
				return false;
			};
			if (matches(last!, name, classes) && outer.every(inside)) declare(css, declared);
		}
		this.resolved.set(key, css);
		return css;
	}
}

export const classesOf = (attrs: ReadonlyMap<string, string>): string[] =>
	(attrs.get('class') ?? '')
		.split(/\s+/)
		.filter((name) => name && name.length <= MAX_TEXT)
		.slice(0, 8);
/** What `outer` and then the element's own CSS say of the text in it. */
export function textOf(css: Css, outer?: Css, align?: string): Css {
	const text = new Map(outer);
	if (align && !css.has('text-align')) text.set('text-align', align);
	for (const [name, value] of css) {
		if (!TEXT.test(name) || /[;{}]/.test(value)) continue;
		if (name === 'font') for (const [part, own] of fontParts(value)) text.set(part, own);
		else text.set(name === 'text-decoration-line' ? 'text-decoration' : name, value);
	}
	return text;
}

/** `italic 700 14px/1.4 Arial`; a system font such as `menu` says nothing. */
function fontParts(value: string): [string, string][] {
	const found = /(?:^| )([\d.]+(?:px|pt))(?![^\s/])/i.exec(value);
	const size = found?.[1];
	if (!found || !size) return [];
	const before = value.slice(0, found.index);
	const after = value.slice(found.index + found[0].length);
	const family = /^(?:\s*\/\s*[\w.%]+)?\s+(\S.*)$/.exec(after)?.[1];
	if (!family || !/^[a-z\d\- ]*$/i.test(before)) return [];
	return [
		['font-weight', /\b(?:bold|bolder|[6-9]00)\b/i.exec(before)?.[0] ?? 'normal'],
		['font-style', /\b(?:italic|oblique)\b/i.test(before) ? 'italic' : 'normal'],
		['font-size', size],
		['font-family', family],
	];
}
