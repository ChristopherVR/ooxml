// A mail body's HTML as a small element tree, without a DOM: the shared tokenizer's tokens, with
// the end tags HTML lets a writer leave out (`<p>`, `<li>`, `<td>`, `<tr>`) closed where a browser
// closes them. The tree is bounded: past `MAX_DEPTH` open elements, further elements are not
// nested (their content joins the deepest one), so a flood of unclosed tags cannot recurse.

import { tokenizeHtml } from '../text/html-tokens';

export interface HtmlElement {
	name: string;
	attrs: Map<string, string>;
	children: HtmlNode[];
	/** An `<svg>` element as written; it has no `children`. */
	markup?: string;
}

export type HtmlNode = HtmlElement | string;

export const MAX_DEPTH = 48;

const VOID = new Set([
	'br',
	'hr',
	'img',
	'col',
	'wbr',
	'input',
	'meta',
	'link',
	'area',
	'base',
	'embed',
	'param',
	'source',
	'track',
]);

/** Elements whose start closes an open `<p>`. */
const CLOSES_P = new Set([
	'p',
	'div',
	'table',
	'ul',
	'ol',
	'dl',
	'h1',
	'h2',
	'h3',
	'h4',
	'h5',
	'h6',
	'blockquote',
	'pre',
	'hr',
	'address',
	'center',
	'section',
	'article',
	'header',
	'footer',
	'form',
	'fieldset',
	'figure',
	'nav',
	'aside',
	'main',
]);

const CELL = new Set(['td', 'th']);
const ROW_GROUP = new Set(['tbody', 'thead', 'tfoot']);

/** The open elements a start tag closes first, and where the search for them stops. */
function implied(name: string): { close: Set<string>; stop: Set<string> } | undefined {
	if (CLOSES_P.has(name)) return { close: new Set(['p']), stop: new Set(['td', 'th', 'table']) };
	if (name === 'li') return { close: new Set(['li']), stop: new Set(['ul', 'ol', 'td', 'table']) };
	if (name === 'dt' || name === 'dd')
		return { close: new Set(['dt', 'dd']), stop: new Set(['dl', 'td', 'table']) };
	if (CELL.has(name)) return { close: CELL, stop: new Set(['tr', 'table']) };
	if (name === 'tr') return { close: new Set(['td', 'th', 'tr']), stop: new Set(['table']) };
	if (ROW_GROUP.has(name))
		return { close: new Set(['td', 'th', 'tr', ...ROW_GROUP]), stop: new Set(['table']) };
	return undefined;
}

/** Elements an end tag may not close through, unless it names a table part itself. */
const SCOPE = new Set(['td', 'th', 'table']);
const TABLE_PARTS = new Set(['td', 'th', 'tr', 'tbody', 'thead', 'tfoot', 'table', 'caption']);

/** The element tree of `html`; `maxTokens` bounds the work for hostile markup. */
export function parseHtmlTree(html: string, maxTokens = 200_000): HtmlElement {
	const root: HtmlElement = { name: '#root', attrs: new Map(), children: [] };
	const stack: HtmlElement[] = [root];
	const top = () => stack[stack.length - 1]!;
	/** Close back to (and including) the nearest open element in `names`, not past `stop`. */
	const closeTo = (names: Set<string>, stop: Set<string>, closeAll = false) => {
		for (let index = stack.length - 1; index > 0; index--) {
			const name = stack[index]!.name;
			if (names.has(name)) {
				stack.length = index;
				if (!closeAll) return true;
				continue;
			}
			if (stop.has(name)) return false;
		}
		return false;
	};

	for (const token of tokenizeHtml(html, maxTokens, { noscript: true, svg: true })) {
		if (token.kind === 'text') {
			if (!token.text) continue;
			const children = top().children;
			const last = children.length - 1;
			if (typeof children[last] === 'string') children[last] += token.text;
			else children.push(token.text);
			continue;
		}
		if (token.kind === 'conditional') continue;
		const name = token.name;
		if (token.kind === 'close') {
			if (name === 'br') top().children.push({ name: 'br', attrs: new Map(), children: [] });
			else if (!VOID.has(name))
				closeTo(new Set([name]), TABLE_PARTS.has(name) ? new Set(['table']) : SCOPE);
			continue;
		}
		const rule = implied(name);
		if (rule) closeTo(rule.close, rule.stop);
		const element: HtmlElement = { name, attrs: token.attrs, children: [] };
		if (token.markup !== undefined) element.markup = token.markup;
		top().children.push(element);
		if (!VOID.has(name) && !token.selfClosing && stack.length < MAX_DEPTH) stack.push(element);
	}
	return root;
}

/** The concatenated text of a node. */
export function nodeText(node: HtmlNode): string {
	if (typeof node === 'string') return node;
	let text = '';
	const walk = (element: HtmlElement, depth: number) => {
		if (depth > MAX_DEPTH) return;
		for (const child of element.children)
			if (typeof child === 'string') text += child;
			else walk(child, depth + 1);
	};
	walk(node, 0);
	return text;
}
