/** Serializes the OMML object trees this package builds back to Office Math markup. */
import { escapeXmlAttribute, escapeXmlText } from './omml-mathml-helpers';
import type { OmmlNode } from './omml-node';
import { mathAttribute, stripXmlOrderSuffix } from './omml-node';

export const OMML_NAMESPACE = 'http://schemas.openxmlformats.org/officeDocument/2006/math';

/**
 * Every Office Math element lists its properties (`m:fPr`, `m:rPr`, ...) before its content, and a
 * run's `m:rPr` comes before its `w:rPr` or `a:rPr`. Trees built here may add properties after the content,
 * so the writer moves them first (and `m:ctrlPr` last): Word refuses markup in any other order.
 */
function schemaOrder(keys: string[]): string[] {
	const rank = (key: string) => {
		const base = stripXmlOrderSuffix(key);
		if (base === 'w:rPr' || base === 'a:rPr') return 1;
		// A control's run properties close its property list and its argument.
		if (base === 'm:ctrlPr') return 3;
		return key.startsWith('@_') || base.endsWith('Pr') ? 0 : 2;
	};
	return keys
		.map((key, index) => ({ key, index, rank: rank(key) }))
		.sort((a, b) => a.rank - b.rank || a.index - b.index)
		.map((entry) => entry.key);
}

/**
 * The name `key` (`@_val`) is written with. Attributes take their element's namespace in Office
 * Math and WordprocessingML (`m:val`, `w:val`), unless they have one; DrawingML's have none.
 */
function attributeName(tag: string, key: string): string {
	const name = key.slice(2);
	const prefix = /^[mw]:/.exec(tag)?.[0];
	return !prefix || tag === 'm:t' || name.includes(':') ? name : prefix + name;
}
const WORD_NAMESPACE = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function element(tag: string, value: unknown): string {
	if (value === undefined || value === null) return '';
	if (Array.isArray(value)) return value.map((item) => element(tag, item)).join('');
	if (typeof value !== 'object') {
		const text = String(value);
		const space = tag === 'm:t' && /^\s|\s$/.test(text) ? ' xml:space="preserve"' : '';
		return `<${tag}${space}>${escapeXmlText(text)}</${tag}>`;
	}
	const node = value as OmmlNode;
	let attributes = '';
	let content = '';
	for (const key of schemaOrder(Object.keys(node))) {
		if (tag === 'm:t' && /^@_(?:xml:)?space$/.test(key)) {
			continue;
		} else if (key.startsWith('@_')) {
			attributes += ` ${attributeName(tag, key)}="${escapeXmlAttribute(String(node[key]))}"`;
		} else if (key === '#text') {
			content += escapeXmlText(String(node[key]));
		} else content += element(stripXmlOrderSuffix(key), node[key]);
	}
	if (tag === 'm:t' && /^\s|\s$/.test(content)) attributes += ' xml:space="preserve"';
	// An empty property list says nothing; it is left out.
	if (!content && !attributes && tag.endsWith('Pr')) return '';
	return content ? `<${tag}${attributes}>${content}</${tag}>` : `<${tag}${attributes}/>`;
}

/**
 * A copy of `tree` as a reader that keeps the names of a file has it: attributes with their prefix
 * and properties first, which is what {@link ommlToXml} writes as text. DrawingML stays as it is.
 */
export function ommlToFileTree(tree: OmmlNode, tag = ''): OmmlNode {
	const copy = (value: unknown, name: string): unknown => {
		if (Array.isArray(value)) return value.map((item) => copy(item, name));
		if (name.startsWith('a:')) return value;
		if (name === 'm:t' && typeof value === 'string' && /^\s|\s$/.test(value))
			return { '@_xml:space': 'preserve', '#text': value };
		return value && typeof value === 'object' ? ommlToFileTree(value as OmmlNode, name) : value;
	};
	const out: OmmlNode = {};
	for (const key of schemaOrder(Object.keys(tree))) {
		if (key.startsWith('@_')) {
			const name = tag === 'm:t' && key === '@_space' ? 'xml:space' : attributeName(tag, key);
			out[`@_${name}`] = tree[key];
			continue;
		}
		if (tree[key] === undefined || tree[key] === null) continue;
		const name = stripXmlOrderSuffix(key);
		const value = key === '#text' ? tree[key] : copy(tree[key], name);
		// An empty property list says nothing; it is left out.
		const isEmpty = value && typeof value === 'object' && Object.keys(value).length === 0;
		if (!isEmpty || !name.startsWith('m:') || !name.endsWith('Pr')) out[key] = value;
	}
	return tag === 'm:groupChrPr' ? standingOnBase(out) : out;
}

/**
 * The properties of a brace, for which a converter does not say that it stands above its base
 * (`m:vertJc`): PowerPoint draws such a base small and the brace apart from it.
 */
function standingOnBase({ 'm:ctrlPr': control, ...props }: OmmlNode): OmmlNode {
	const position = props['m:pos'] as OmmlNode | undefined;
	const isAbove = mathAttribute(position, 'val') === 'top' && props['m:vertJc'] === undefined;
	return {
		...props,
		...(isAbove && { 'm:vertJc': { '@_m:val': 'bot' } }),
		...(control !== undefined && { 'm:ctrlPr': control }),
	};
}

/** Markup for a tree whose root key is `m:oMath` or `m:oMathPara`, with the math namespace declared. */
export function ommlToXml(tree: OmmlNode): string {
	const markup = Object.keys(tree)
		.map((key) => element(stripXmlOrderSuffix(key), tree[key]))
		.join('');
	const w = markup.includes('<w:') ? ` xmlns:w="${WORD_NAMESPACE}"` : '';
	return markup.replace(/^<([\w:]+)/, `<$1 xmlns:m="${OMML_NAMESPACE}"${w}`);
}
