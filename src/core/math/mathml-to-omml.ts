/**
 * MathML, as web pages and other programs put it on the clipboard, as an Office Math tree of the
 * shape `latex-to-omml` builds and every renderer and writer here reads. What an element means that
 * is not known is its content, so nothing of a formula is dropped; markup past a limit is refused.
 * Loaded on first use through `loadMathmlReader`.
 *
 * @module math/mathml-to-omml
 */
import { mergeSiblings, NARY_MAP } from './index';
import { mathLetters } from './mathml-letters';
import { ems, enclosed, markedNode, root, run, upright, withScripts, words } from './mathml-build';
import { type RowItem, delimited, rowContent, rowNodes, value } from './mathml-row';
import {
	type MathmlElement,
	isMathmlAnnotation,
	mathmlTokenText,
	parseMathml,
} from './mathml-tree';
import type { OmmlNode } from './omml-node';

export { mathmlText } from './mathml-tree';

const MAX_COLUMNS = 64;
/** The cells of all tables of a formula; a short row is filled up, so a few characters make many. */
const MAX_CELLS = 1024;
/** Deeper than this an equation is refused when someone else opens it (`plain-equation`). */
const MAX_TREE_DEPTH = 200;

/** The mark that a name is a function of what follows. */
const APPLIES = '\u2061';
const NARY = new Set([...Object.values(NARY_MAP), '∯', '∰', '⨁', '⨂', '⨀', '⨄', '⨆']);

const childElements = ({ children }: MathmlElement): MathmlElement[] =>
	children.filter((child): child is MathmlElement => typeof child === 'object');

class MathmlReader {
	/** The `mathvariant` that the elements around say. */
	private variant: string | undefined;
	private cells = 0;

	/** The children of `element` as the pieces of one row. */
	row(element: MathmlElement): RowItem[] {
		const outer = this.variant;
		this.variant = element.attrs.get('mathvariant')?.toLowerCase() ?? outer;
		const items: RowItem[] = [];
		for (const child of element.children) {
			if (typeof child === 'object') {
				for (const item of this.items(child)) {
					const name = item.operator === APPLIES && items.at(-1)?.name;
					if (name) name.applied = true;
					else items.push(item);
				}
			} else if (child.trim()) {
				// Text that is in no token, which MathML does not allow but pages have.
				items.push({ nodes: [words(child.replace(/\s+/gu, ' '))] });
			}
		}
		this.variant = outer;
		return items;
	}

	/** One argument of a structure: a whole row, or nothing. */
	private content(element: MathmlElement | undefined): OmmlNode {
		return element ? rowContent(this.items(element)) : {};
	}

	/** The row in an element that groups: one piece, unless it only wraps one. */
	private group(element: MathmlElement): RowItem[] {
		const items = this.row(element);
		if (items.length < 2) return items;
		const nodes = rowNodes(items);
		const isDelimited = nodes.length === 1 && nodes[0]!['m:d'] !== undefined;
		return [{ nodes, ...(isDelimited && { shape: 'delimited' as const }) }];
	}

	private items(element: MathmlElement): RowItem[] {
		const [first, second, third] = childElements(element);
		const { attrs } = element;
		switch (element.name) {
			case 'mi':
			case 'mn':
			case 'mo':
			case 'mtext':
			case 'ms':
				return this.token(element);
			case 'mspace':
				return this.space(element);
			case 'mfrac': {
				const isStack = Number.parseFloat(attrs.get('linethickness') ?? '1') === 0;
				const type = isStack ? 'noBar' : attrs.get('bevelled') === 'true' ? 'skw' : undefined;
				const fraction: OmmlNode = {
					...(type && { 'm:fPr': { 'm:type': value(type) } }),
					'm:num': this.content(first),
					'm:den': this.content(second),
				};
				return [{ nodes: [{ 'm:f': fraction }] }];
			}
			case 'msqrt':
				return [{ nodes: [root(rowContent(this.row(element)))] }];
			case 'mroot':
				return [{ nodes: [root(this.content(first), this.content(second))] }];
			case 'msub':
				return this.scripts(first, second, undefined, false);
			case 'msup':
				return this.scripts(first, undefined, second, false);
			case 'msubsup':
				return this.scripts(first, second, third, false);
			case 'munder':
				return this.scripts(first, second, undefined, true);
			case 'mover':
				return this.scripts(first, undefined, second, true);
			case 'munderover':
				return this.scripts(first, second, third, true);
			case 'mmultiscripts':
				return this.multiscripts(element);
			case 'mtable':
				return [{ nodes: [this.table(element)], shape: 'table' }];
			case 'mfenced':
				return [{ nodes: [this.fenced(element)], shape: 'delimited' }];
			case 'mphantom': {
				const hidden = { 'm:phantPr': { 'm:show': value('0') } };
				return [{ nodes: [{ 'm:phant': { ...hidden, 'm:e': rowContent(this.row(element)) } }] }];
			}
			case 'menclose':
				return [{ nodes: [enclosed(attrs.get('notation'), rowContent(this.row(element)))] }];
			case 'semantics':
			case 'maction':
				// The first child is what is shown; the others say or do something else.
				return first && !isMathmlAnnotation(first) ? this.items(first) : [];
			case 'annotation':
			case 'annotation-xml':
			case 'maligngroup':
			case 'malignmark':
			case 'none':
			case 'mprescripts':
				return [];
			default:
				return this.group(element);
		}
	}

	private token(element: MathmlElement): RowItem[] {
		const { name, attrs } = element;
		const text = mathmlTokenText(element);
		const variant = attrs.get('mathvariant')?.toLowerCase() ?? this.variant;
		if (name === 'mtext' || name === 'ms') {
			const quote = (side: string) => (name === 'ms' ? (attrs.get(side) ?? '"').slice(0, 8) : '');
			const shown = `${quote('lquote')}${text}${quote('rquote')}`;
			return shown ? [{ nodes: [words(shown)] }] : [];
		}
		if (name === 'mo' && !text) return [{ nodes: [], operator: '' }];
		const styled = mathLetters(text, variant ?? '');
		if (!styled) return [];
		if (name === 'mn') return [{ nodes: [run(styled)] }];
		const letters = Array.from(styled).length;
		const isName = letters > 1 && /^[\p{L}\s]+$/u.test(text) && styled === text;
		if (name === 'mi' || isName) {
			if (!isName || variant === 'italic')
				return [{ nodes: [variant === 'normal' ? upright(styled) : run(styled)] }];
			// Whether an argument follows is known once the next piece is read.
			return [{ nodes: [upright(styled)], name: { applied: false } }];
		}
		if (/^[\u2061-\u2064]+$/u.test(text))
			return text === APPLIES ? [{ nodes: [], operator: text }] : [];
		const isFence =
			attrs.get('fence') === 'true' ||
			/^(?:open|close)$/iu.test(attrs.get('data-mjx-texclass') ?? '');
		return [
			{
				nodes: [run(styled)],
				operator: text,
				...(isFence && { isFence }),
				...(NARY.has(text) && { nary: { character: text, isStacked: false } }),
			},
		];
	}

	private space({ attrs }: MathmlElement): RowItem[] {
		const width = ems(attrs.get('width'));
		if (!width || width < 0.1) return [];
		const space =
			width < 0.2 ? '\u2009' : width < 0.4 ? '\u2005' : width < 0.8 ? '\u2002' : '\u2003';
		return [{ nodes: [run(space.repeat(Math.min(4, Math.max(1, Math.round(width)))))] }];
	}

	/** A base with what is at its corners, or (`isStacked`) above and below it. */
	private scripts(
		baseElement: MathmlElement | undefined,
		lower: MathmlElement | undefined,
		upper: MathmlElement | undefined,
		isStacked: boolean,
	): RowItem[] {
		const pieces = baseElement ? this.items(baseElement) : [];
		const base = pieces.length === 1 ? pieces[0] : undefined;
		if (base?.nary && !base.nary.sub && !base.nary.sup) {
			const sub = lower && this.content(lower);
			const sup = upper && this.content(upper);
			const nodes = [withScripts(mergeSiblings(base.nodes), sub, sup, isStacked)];
			return [{ nodes, nary: { ...base.nary, sub, sup, isStacked } }];
		}
		const named = base?.name && { name: base.name };
		if (isStacked) {
			let node = rowContent(pieces);
			if (lower) node = this.marked(node, lower, 'under');
			if (upper) node = this.marked(node, upper, 'over');
			return [{ nodes: [node], ...named }];
		}
		const sub = lower && this.content(lower);
		const sup = upper && this.content(upper);
		const nodes = [withScripts(rowContent(pieces), sub, sup, false)];
		const isBare = pieces.every((piece) => piece.nodes.length === 0);
		return [{ nodes, ...named, ...(isBare && { prescript: { sub: sub ?? {}, sup: sup ?? {} } }) }];
	}

	/** `base` with an accent, a line or a brace, or else a limit, `over` or `under` it. */
	private marked(base: OmmlNode, script: MathmlElement, place: 'over' | 'under'): OmmlNode {
		const pieces = this.items(script);
		const mark = pieces.length === 1 ? pieces[0]!.operator : undefined;
		const node = mark && markedNode(base, mark, place, stretchy(script) !== 'false');
		if (node) return node;
		const limit = { 'm:e': base, 'm:lim': rowContent(pieces) };
		return place === 'over' ? { 'm:limUpp': limit } : { 'm:limLow': limit };
	}

	private multiscripts(element: MathmlElement): RowItem[] {
		const [base, ...scripts] = childElements(element);
		const split = scripts.findIndex(({ name }) => name === 'mprescripts');
		const after = split < 0 ? scripts : scripts.slice(0, split);
		const before = split < 0 ? [] : scripts.slice(split + 1);
		let node = this.content(base);
		const isEmpty = (script: MathmlElement | undefined) =>
			!script || script.name === 'none' || (script.name === 'mrow' && !script.children.length);
		const argument = (script: MathmlElement | undefined) =>
			isEmpty(script) ? undefined : this.content(script);
		for (let at = 0; at < after.length; at += 2)
			node = withScripts(node, argument(after[at]), argument(after[at + 1]), false);
		for (let at = 0; at < before.length; at += 2) {
			const [sub = {}, sup = {}] = [argument(before[at]), argument(before[at + 1])];
			node = { 'm:sPre': { 'm:sub': sub, 'm:sup': sup, 'm:e': node } };
		}
		return [{ nodes: [node] }];
	}

	private table(element: MathmlElement): OmmlNode {
		const rows = childElements(element).map((line) => {
			const isRow = line.name === 'mtr' || line.name === 'mlabeledtr';
			const cells = isRow ? childElements(line) : [line];
			// The label of a numbered line is written first and shown beside it.
			if (line.name === 'mlabeledtr') cells.push(...cells.splice(0, 1));
			return cells;
		});
		const columns = Math.max(1, ...rows.map((cells) => cells.length));
		this.cells += columns * rows.length;
		if (columns > MAX_COLUMNS || this.cells > MAX_CELLS)
			throw new Error('MathML table exceeds the cell limit');
		const sides = (element.attrs.get('columnalign') ?? '').trim().split(/\s+/u);
		const side = (column: number): string => {
			const name = sides[Math.min(column, sides.length - 1)]!;
			return name === 'left' || name === 'right' ? name : 'center';
		};
		const specs: { count: number; side: string }[] = [];
		for (let column = 0; column < columns; column++) {
			const last = specs.at(-1);
			if (last?.side === side(column)) last.count++;
			else specs.push({ count: 1, side: side(column) });
		}
		const groups = specs.map(({ count, side: name }) => ({
			'm:mcPr': { 'm:count': value(String(count)), 'm:mcJc': value(name) },
		}));
		return {
			'm:m': {
				'm:mPr': { 'm:mcs': { 'm:mc': groups.length === 1 ? groups[0] : groups } },
				'm:mr': rows.map((cells) => ({
					'm:e': Array.from({ length: columns }, (_, column) => {
						const cell = cells[column];
						return cell ? rowContent(cell.name === 'mtd' ? this.row(cell) : this.items(cell)) : {};
					}),
				})),
			},
		};
	}

	private fenced(element: MathmlElement): OmmlNode {
		const { attrs } = element;
		const mark = (name: string, usual: string) => (attrs.get(name) ?? usual).trim().slice(0, 4);
		const contents = childElements(element).map((child) => this.content(child));
		const separators = Array.from((attrs.get('separators') ?? ',').replace(/\s+/gu, ''));
		const open = mark('open', '(');
		const close = mark('close', ')');
		if (contents.length < 2) return delimited(open, close, contents.length ? contents : [{}]);
		if (separators.length === 1) return delimited(open, close, contents, separators[0]);
		// Office Math has one separator for a pair of delimiters; others are text.
		const pieces = contents.flatMap((content, index) => {
			const separator = index > 0 ? separators[Math.min(index, separators.length) - 1] : undefined;
			return separator ? [run(separator), content] : [content];
		});
		return delimited(open, close, [mergeSiblings(pieces)]);
	}
}

const stretchy = (script: MathmlElement): string | undefined =>
	script.attrs.get('stretchy') ??
	(script.name === 'mo' ? undefined : childElements(script)[0]?.attrs.get('stretchy'));

/** Whether `tree` is not too deep for what reads it next; brackets and sums nest it without elements. */
function isShallow(tree: OmmlNode): boolean {
	const rest: [node: unknown, depth: number][] = [[tree, 0]];
	for (let next = rest.pop(); next; next = rest.pop()) {
		const [node, depth] = next;
		if (typeof node !== 'object' || node === null) continue;
		if (depth > MAX_TREE_DEPTH) return false;
		for (const child of Object.values(node)) rest.push([child, depth + 1]);
	}
	return true;
}

/**
 * The equation of a `<math>` element, as `{ 'm:oMath': ... }`. `undefined` when it shows nothing, or
 * goes past a limit: what it says is then `mathmlText`.
 */
export function convertMathmlToOmml(markup: string): OmmlNode | undefined {
	try {
		const math = parseMathml(markup);
		if (!math) return undefined;
		const reader = new MathmlReader();
		const tree = { 'm:oMath': rowContent(reader.row(math)) };
		return Object.keys(tree['m:oMath']).length > 0 && isShallow(tree) ? tree : undefined;
	} catch {
		return undefined;
	}
}
