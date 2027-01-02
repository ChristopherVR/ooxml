/**
 * Whether a layout, a master or a theme that somebody sent has the structure PowerPoint asks for.
 *
 * One element it does not know, one that is missing or out of order, or a value of the wrong kind is
 * enough for PowerPoint to refuse a whole presentation, and this is another person's file. The frame,
 * the shapes with their text, and the theme are looked at (`layout-grammar.ts`). Extensions,
 * animations, tables, charts and diagrams are not, nor are the names of preset shapes, colours and
 * effects.
 *
 * @module core/carried/layout-structure
 */
import { NS, type XmlDocument, type XmlElement } from '../../../xml/index';
import { GRAMMAR, GROUPS } from './layout-grammar';

/** One place in the order of children. */
interface Item {
	/** The line that describes each element that can be here. */
	readonly names: ReadonlyMap<string, string>;
	readonly least: number;
	readonly most: number;
}

interface Attribute {
	readonly isValid: (value: string) => boolean;
	readonly isRequired: boolean;
}

interface Line {
	readonly attributes: ReadonlyMap<string, Attribute>;
	readonly items: readonly Item[];
}

const MAX_COORDINATE = 27_273_042_316_900;
const between =
	(least: number, most: number) =>
	(value: string): boolean =>
		/^[+-]?\d{1,15}$/u.test(value) && Number(value) >= least && Number(value) <= most;
const like =
	(pattern: RegExp) =>
	(value: string): boolean =>
		pattern.test(value);

const int = between(-2_147_483_648, 2_147_483_647);
const coordinate = between(-MAX_COORDINATE, MAX_COORDINATE);
const isMeasure = like(/^-?\d{1,9}(?:\.\d{1,9})?(?:mm|cm|in|pt|pc|pi)$/u);

const TYPES: Readonly<Record<string, (value: string) => boolean>> = {
	b: like(/^(?:true|false|0|1)$/u),
	i: int,
	u: between(0, 4_294_967_295),
	c: (value) => coordinate(value) || isMeasure(value),
	size0: between(0, MAX_COORDINATE),
	size: between(100, 400_000),
	p: (value) => int(value) || /^-?\d{1,9}(?:\.\d{1,15})?%$/u.test(value),
	s: (value) => value.length <= 65_535,
	w: like(/^[a-z]\w{0,63}$/iu),
	x: like(/^(?:[\da-f]{2})*$/iu),
	hex: like(/^[\da-f]{6}$/iu),
	map: like(/^(?:dk[12]|lt[12]|accent[1-6]|hlink|folHlink)$/u),
};

function readItem(text: string): Item {
	const [, inner = '', mark] = /^\(?(.*?)\)?([?*+]?)$/u.exec(text) ?? [];
	const names = inner.split('|').map((name): [string, string] => {
		const [element = '', line = element] = name.split('>');
		return [element, line];
	});
	return {
		names: new Map(names),
		least: mark === '?' || mark === '*' ? 0 : 1,
		most: mark === '*' || mark === '+' ? Infinity : 1,
	};
}

function readLine(text: string): [string, Line] {
	const [start = '', end = ''] = text.split(/ :(?: |$)/u);
	const [name = '', ...attributes] = start.split(' ');
	const children = end.replace(/\{(\w+)\}/gu, (_whole, group: string) => GROUPS[group] ?? '');
	return [
		name,
		{
			attributes: new Map(
				attributes.map((attribute) => {
					const [, key = '', type = '', mark] = /^(\w+)=([^!]+)(!?)$/u.exec(attribute) ?? [];
					const values = new Set(type.split('|'));
					const isValid = TYPES[type] ?? ((value: string) => values.has(value));
					return [key, { isValid, isRequired: mark === '!' }];
				}),
			),
			items: children.split(' ').filter(Boolean).map(readItem),
		},
	];
}

let lines: ReadonlyMap<string, Line> | undefined;
const lineOf = (name: string): Line | undefined => {
	lines ??= new Map(GRAMMAR.trim().split('\n').map(readLine));
	return lines.get(name);
};

const nameOf = ({ namespaceURI, localName }: XmlElement): string | undefined => {
	if (namespaceURI === NS.a) return localName ?? undefined;
	return namespaceURI === NS.p ? `p:${localName}` : undefined;
};

const elementsIn = (node: XmlElement): XmlElement[] =>
	Array.from(node.childNodes).filter((child): child is XmlElement => child.nodeType === 1);

const hasText = (node: XmlElement): boolean =>
	Array.from(node.childNodes).some(
		({ nodeType, nodeValue }) => (nodeType === 3 || nodeType === 4) && nodeValue?.trim(),
	);

class Checker {
	/** Children are looked at once for each way a choice can be taken, those below them only once. */
	readonly #known = new Map<XmlElement, boolean>();

	constructor(private readonly ignorable: ReadonlySet<string | null>) {}

	/**
	 * The children with each choice taken: the first one, or else the fallback. `undefined` when one is
	 * of a kind nobody has to know. What a choice says is for newer readers is left out.
	 */
	#children(node: XmlElement, takesFallback: boolean, isNewer = false): XmlElement[] | undefined {
		const found: XmlElement[] = [];
		for (const child of elementsIn(node)) {
			if (child.namespaceURI !== NS.mc) {
				if (nameOf(child) !== undefined) found.push(child);
				else if (!isNewer && !this.ignorable.has(child.namespaceURI)) return undefined;
				continue;
			}
			if (child.localName !== 'AlternateContent') return undefined;
			const branches = elementsIn(child);
			const [first] = branches;
			if (first?.localName !== 'Choice' || !first.getAttribute('Requires')) return undefined;
			const branch = takesFallback
				? branches.find(({ localName }) => localName === 'Fallback')
				: first;
			const inner = branch ? this.#children(branch, takesFallback, !takesFallback) : [];
			if (!inner) return undefined;
			for (const element of inner) found.push(element);
		}
		return found;
	}

	#hasAttributes(node: XmlElement, { attributes }: Line): boolean {
		const seen = new Set<string>();
		for (const { name, namespaceURI, localName, value } of Array.from(node.attributes)) {
			if (name === 'xmlns' || name.startsWith('xmlns:') || name.startsWith('xml:')) continue;
			if (namespaceURI) {
				const isKnown = namespaceURI === NS.r || namespaceURI === NS.mc;
				if (!isKnown && !this.ignorable.has(namespaceURI)) return false;
				continue;
			}
			if (!attributes.get(localName ?? name)?.isValid(value)) return false;
			seen.add(localName ?? name);
		}
		return [...attributes].every(([name, { isRequired }]) => !isRequired || seen.has(name));
	}

	isValid(node: XmlElement, name: string): boolean {
		let isKnown = this.#known.get(node);
		if (isKnown === undefined) this.#known.set(node, (isKnown = this.#isValid(node, name)));
		return isKnown;
	}

	#isValid(node: XmlElement, name: string): boolean {
		const line = lineOf(name);
		if (!line) return true;
		if (!this.#hasAttributes(node, line) || (name !== 't' && hasText(node))) return false;
		const hasChoice = elementsIn(node).some(({ namespaceURI }) => namespaceURI === NS.mc);
		const isInOrder = (takesFallback: boolean): boolean => {
			const children = this.#children(node, takesFallback);
			if (!children) return false;
			let next = 0;
			for (const { names, least, most } of line.items) {
				let count = 0;
				for (; count < most && next < children.length; count += 1, next += 1) {
					const child = children[next]!;
					const below = names.get(nameOf(child)!);
					if (below === undefined) break;
					if (!this.isValid(child, below)) return false;
				}
				if (count < least) return false;
			}
			return next === children.length;
		};
		return isInOrder(false) && (!hasChoice || isInOrder(true));
	}
}

/** `root`: the name of the root element, with its prefix when it is of PresentationML. */
export function hasStructure(
	document: XmlDocument,
	root: 'p:sldLayout' | 'p:sldMaster' | 'theme',
): boolean {
	const top = document.documentElement;
	const prefixes = (top.getAttributeNS(NS.mc, 'Ignorable') ?? '').split(/\s+/u).filter(Boolean);
	const ignorable = prefixes.map((prefix) => top.getAttribute(`xmlns:${prefix}`));
	if (nameOf(top) !== root || ignorable.includes(null)) return false;
	return new Checker(new Set(ignorable)).isValid(top, root);
}
