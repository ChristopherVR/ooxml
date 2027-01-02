/**
 * A row of MathML put together as Office Math. MathML writes a sum, its limits and its body side by
 * side, and brackets beside what they hold; in Office Math the body and the content are inside.
 *
 * @module math/mathml-row
 */
import { mergeSiblings } from './index';
import type { OmmlNode } from './omml-node';

/** One piece of a row, before its neighbours are known. */
export interface RowItem {
	nodes: OmmlNode[];
	/** The text of an operator (`<mo>`); empty for a delimiter that is left out. */
	operator?: string;
	/** The author says that the operator is a delimiter. */
	isFence?: boolean;
	/** A sum, an integral, ...: takes what follows as its body. */
	nary?: NaryOperator;
	/** The name of a function, `applied` when what follows is its argument. */
	name?: { applied: boolean };
	/** Scripts without a base, which stand before what follows. */
	prescript?: { sub: OmmlNode; sup: OmmlNode };
	/** A table, a bracketed piece or a whole function or sum. */
	shape?: 'table' | 'delimited' | 'body';
}

export interface NaryOperator {
	character: string;
	sub?: OmmlNode | undefined;
	sup?: OmmlNode | undefined;
	/** The limits stand above and below, not beside. */
	isStacked: boolean;
}

export const value = (text: string): OmmlNode => ({ '@_val': text });

const CLOSING: Readonly<Record<string, string>> = {
	'(': ')',
	'[': ']',
	'{': '}',
	'⟨': '⟩',
	'⌈': '⌉',
	'⌊': '⌋',
};
const BARS = new Set(['|', '‖', '∥', '∣']);
const OPENING = new Set(Object.keys(CLOSING));
const DELIMITERS = new Set([...OPENING, ...Object.values(CLOSING), ...BARS]);

/** `contents` between two delimiters; an empty one is not drawn. */
export function delimited(
	open: string,
	close: string,
	contents: OmmlNode[],
	separator?: string,
): OmmlNode {
	const properties: OmmlNode = {};
	if (open !== '(') properties['m:begChr'] = value(open);
	if (separator !== undefined) properties['m:sepChr'] = value(separator);
	if (close !== ')') properties['m:endChr'] = value(close);
	return {
		'm:d': {
			...(Object.keys(properties).length > 0 && { 'm:dPr': properties }),
			'm:e': contents.length === 1 ? contents[0] : contents,
		},
	};
}

const merged = (items: readonly RowItem[]): OmmlNode =>
	mergeSiblings(items.flatMap(({ nodes }) => nodes));

/** Each bracket with the one that closes it, as one piece with what is between them. */
function pairBrackets(items: readonly RowItem[]): RowItem[] {
	const open: { bracket?: RowItem; content: RowItem[] }[] = [{ content: [] }];
	for (const item of items) {
		const { bracket, content } = open[open.length - 1]!;
		if (item.operator && OPENING.has(item.operator)) {
			open.push({ bracket: item, content: [] });
		} else if (bracket && CLOSING[bracket.operator!] === item.operator && content.length > 0) {
			open.pop();
			const inside = merged(takeBodies(content));
			const nodes = [delimited(bracket.operator!, item.operator!, [inside])];
			open[open.length - 1]!.content.push({ nodes, shape: 'delimited' });
		} else content.push(item);
	}
	// A bracket that is never closed is only a character.
	return open.flatMap(({ bracket, content }) => (bracket ? [bracket, ...content] : content));
}

/** A row that starts and ends with delimiters of two kinds, with bars, or with only one. */
function pairEnds(items: RowItem[]): RowItem[] {
	const [first] = items;
	const last = items[items.length - 1];
	if (!first || !last || items.length < 2) return items;
	const isEnd = (item: RowItem) => item.operator === '' || DELIMITERS.has(item.operator ?? ' ');
	// A case distinction: a brace before a table, and nothing after it.
	if (items.length === 2 && first.operator === '{' && last.shape === 'table')
		return [{ nodes: [delimited('{', '', [merged([last])])], shape: 'delimited' }];
	const content = items.slice(1, -1);
	if (!isEnd(first) || !isEnd(last) || content.length === 0) return items;
	const isBars =
		BARS.has(first.operator!) &&
		first.operator === last.operator &&
		!content.some(({ operator }) => operator === first.operator);
	const isWritten = Boolean(first.isFence && last.isFence);
	const isHalf = (first.operator === '') !== (last.operator === '');
	if (!isBars && !isWritten && !isHalf) return items;
	const nodes = [delimited(first.operator!, last.operator!, [merged(takeBodies(content))])];
	return [{ nodes, shape: 'delimited' }];
}

/** What ends the body of a sum or the argument of a function. */
const ENDS_BODY = /^[=<>≤≥≠≈≡≅∼≃∝≪≫∈∉⊂⊃⊆⊇→←↔⇒⇐⇔↦∧∨,;:+\-−±∓|‖)\]}⟩⌉⌋]$/u;
const SIGN = /^[+\-−±∓]$/u;

/**
 * Give each sum and each function what belongs to it. From the right, so the body of a sum already
 * has the bodies in it; every piece is moved once.
 */
function takeBodies(items: readonly RowItem[]): RowItem[] {
	/** What is done, the next piece last. */
	const after: RowItem[] = [];
	const body = (isArgument: boolean): RowItem[] => {
		const taken: RowItem[] = [];
		for (let next = after.at(-1); next; next = after.at(-1)) {
			const { operator, shape } = next;
			if (operator !== undefined && ENDS_BODY.test(operator)) {
				if (taken.length > 0 || !SIGN.test(operator) || after.length < 2) break;
			}
			if (isArgument && taken.length > 0 && shape === 'body') break;
			taken.push(after.pop()!);
			if (isArgument && taken.length === 1 && shape === 'delimited') break;
		}
		return taken;
	};
	for (let at = items.length - 1; at >= 0; at--) {
		const item = items[at]!;
		const { nary, name, prescript } = item;
		if (nary) {
			const taken = body(false);
			after.push(
				taken.length > 0
					? { nodes: [naryNode(nary, merged(taken))], shape: 'body' }
					: { nodes: item.nodes },
			);
		} else if (name?.applied) {
			const taken = body(true);
			after.push(
				taken.length > 0
					? {
							nodes: [{ 'm:func': { 'm:fName': merged([item]), 'm:e': merged(taken) } }],
							shape: 'body',
						}
					: { nodes: item.nodes },
			);
		} else if (prescript && after.length > 0 && after.at(-1)!.operator === undefined) {
			const base = after.pop()!;
			after.push({
				nodes: [
					{ 'm:sPre': { 'm:sub': prescript.sub, 'm:sup': prescript.sup, 'm:e': merged([base]) } },
				],
			});
		} else after.push(item);
	}
	return after.reverse();
}

function naryNode({ character, sub, sup, isStacked }: NaryOperator, body: OmmlNode): OmmlNode {
	return {
		'm:nary': {
			'm:naryPr': {
				'm:chr': value(character),
				'm:limLoc': value(isStacked ? 'undOvr' : 'subSup'),
				...(!sub && { 'm:subHide': value('1') }),
				...(!sup && { 'm:supHide': value('1') }),
			},
			'm:sub': sub ?? {},
			'm:sup': sup ?? {},
			'm:e': body,
		},
	};
}

/** The pieces of a row as Office Math, side by side. */
export const rowNodes = (items: readonly RowItem[]): OmmlNode[] =>
	takeBodies(pairEnds(pairBrackets(items))).flatMap(({ nodes }) => nodes);

/** The pieces of a row as the content of one argument (`m:e`, `m:num`, ...). */
export const rowContent = (items: readonly RowItem[]): OmmlNode => mergeSiblings(rowNodes(items));
