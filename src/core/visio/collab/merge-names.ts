// The names of pages, masters and styles. A formula, a link or a cached page name means the page
// that has the name in the version it is from. While versions are merged it holds that page itself,
// so it follows when the page is renamed or gets another name because two have the same.
import { type QualifiedList, mapPageQualifiers } from '../formula-page-qualifier';
import { type Value, isMaster, isScope, keyOf, presenceOf } from './merge-model';
import { type Nodes, isMine } from './merge-numbers';
import { trailingNumber } from './merge-parts';
import type { Piece } from './pieces';
import { setAttr } from './read-shapes';
import { attrOf, escapeAttr, openOf, unescapeAttr } from './scan';

type NameKey = 'Name' | 'NameU';
const KEYS = ['Name', 'NameU'] as const;
/** What the names are by: `Pages`, `Masters` or, for a style, `Styles`. */
const listOf = (node: string): QualifiedList | 'Styles' =>
	node.startsWith('style:') ? 'Styles' : isMaster(node) ? 'Masters' : 'Pages';

/** Stands for a name of a page or master: `@name:` for the local one, `@nameU:` for the other. */
const token = (node: string, key: NameKey): string =>
	`@${key === 'Name' ? 'name' : 'nameU'}:${encodeURIComponent(node)}`;
const TOKEN = /^@(name|nameU):([\w.~%-]+)/;
type NameOf = (node: string, key: NameKey) => string | undefined;

const quoted = (text: string): string => text.replaceAll('"', '""');
/** For a value between double quotes, where a line break would else become a space. */
const escapeValue = (value: string): string =>
	escapeAttr(value).replace(/[\t\r\n]/g, (char) => `&#${char.charCodeAt(0)};`);

/** A formula with other names in it: of `Pages[..]!` and `Masters[..]!`, and of links. */
function mapFormula(
	formula: string,
	qualifier: (list: QualifiedList, name: string) => string | undefined,
	link: (address: string) => string | undefined,
): string {
	let text = formula;
	for (const list of ['Pages', 'Masters'] as const)
		text = mapPageQualifiers(
			text,
			(name, raw) => {
				const next = qualifier(list, name);
				if (next === undefined) return raw;
				const mark = /\[\s*(['"])/.exec(raw)?.[1] ?? (/['"\]]/.test(next) ? "'" : '');
				return `${list}[${mark}${mark ? next.replaceAll(mark, mark + mark) : next}${mark}]!`;
			},
			list,
		);
	return text.replace(
		/\b((?:GOTOPAGE\s*\(|HYPERLINK\s*\(\s*""\s*,)\s*)"((?:[^"]|"")*)"/gi,
		(all, head: string, address: string) => {
			const next = link(address.replaceAll('""', '"'));
			return next === undefined ? all : `${head}"${quoted(next)}"`;
		},
	);
}

/** The names of the pages and masters of one version. */
export class ScopeNames {
	readonly #names = new Map<string, Partial<Record<NameKey, string>>>();
	readonly #nodes = new Map<string, string>();
	constructor(readonly base?: ScopeNames) {}

	add(node: string, open: string): void {
		const names: Partial<Record<NameKey, string>> = {};
		for (const key of KEYS) {
			const value = attrOf(open, key);
			if (value === undefined) continue;
			names[key] = unescapeAttr(value);
			const at = `${listOf(node)} ${key} ${names[key].toLowerCase()}`;
			if (!this.#nodes.has(at)) this.#nodes.set(at, node);
		}
		this.#names.set(node, names);
	}
	readonly nameOf: NameOf = (node, key) => {
		const own = this.#names.get(node);
		if (!own) return this.base?.nameOf(node, key);
		return own[key] ?? own[key === 'Name' ? 'NameU' : 'Name'];
	};
	/** What has a name; a name that nothing has now is that of the opened file. */
	#find(list: QualifiedList, name: string, keys: readonly NameKey[]): string | undefined {
		for (const key of keys) {
			const node = this.#nodes.get(`${list} ${key} ${name.toLowerCase()}`);
			if (node !== undefined) return node;
		}
		const { base } = this;
		return base && base.#find(list, name, keys);
	}
	/** An address in the drawing, such as `Page-1/Sheet.2`, with the page itself. */
	#link(address: string): string | undefined {
		for (let end = address.length; end > 0; end = address.lastIndexOf('/', end - 1)) {
			const node = this.#find('Pages', address.slice(0, end), KEYS);
			if (node !== undefined) return token(node, 'Name') + address.slice(end);
		}
		return undefined;
	}

	/** The cell `xml` on `scope` with pages and masters in the place of their names. */
	replace(xml: string, scope: string, isLink: boolean): string {
		if (!isLink && !/Pages|Masters|PAGENAME|HYPERLINK/i.test(xml) && !/GOTOPAGE/i.test(xml))
			return xml;
		const open = openOf(xml);
		const value = unescapeAttr(attrOf(open, 'V') ?? '');
		const formula = unescapeAttr(attrOf(open, 'F') ?? '');
		let tag = open;
		const change = (name: 'V' | 'F', from: string, to: string | undefined): void => {
			if (to !== undefined && to !== from) tag = setAttr(tag, name, escapeValue(to));
		};
		if (isLink) {
			change('V', value, this.#link(value));
			if (/^"(?:[^"]|"")*"$/.test(formula)) {
				const next = this.#link(formula.slice(1, -1).replaceAll('""', '"'));
				change('F', formula, next && `"${quoted(next)}"`);
			}
			return tag + xml.slice(open.length);
		}
		const next = mapFormula(
			formula,
			(list, name) => {
				const node = this.#find(list, name, ['NameU', 'Name']);
				return node && token(node, 'NameU');
			},
			(address) => this.#link(address),
		);
		change('F', formula, next);
		// The name of a page as a formula last read it.
		const read =
			/^=?\s*(?:Pages\[['"]?@nameU:([^\]'"]+)['"]?\]!ThePage!\s*)?PAGENAME\(\s*(?:(0|750)\s*)?\)\s*$/i.exec(
				next,
			);
		if (read) {
			const node = read[1] === undefined ? scope : decodeURIComponent(read[1]);
			const key = read[2] === '750' ? 'NameU' : 'Name';
			if (isScope(node) && !isMaster(node) && this.nameOf(node, key) === value)
				change('V', value, token(node, key));
		}
		return tag + xml.slice(open.length);
	}
}

/** Whether a cell is the address of a link to a page of the drawing itself. */
export function isPageLink(path: string, pieces: readonly Piece[]): boolean {
	const row = /^(s\/Hyperlink\/.*\/c\/)SubAddress$/.exec(path)?.[1];
	if (row === undefined) return false;
	const file = pieces.find((piece) => piece.path === `${row}Address`);
	return !file || !attrOf(openOf(file.text), 'V');
}

/** `xml` with the names of the pages and masters that stand in it. */
export function fillNames(xml: string, nameOf: NameOf): string {
	if (!/@nameU?:/.test(xml)) return xml;
	const fill = (text: string): string | undefined => {
		const [all, key, node] = TOKEN.exec(text) ?? [];
		if (all === undefined) return undefined;
		const name = nameOf(decodeURIComponent(node!), key === 'name' ? 'Name' : 'NameU');
		return name === undefined ? undefined : name + text.slice(all.length);
	};
	return xml.replace(
		/(\s([FV])\s*=\s*)"([^"]*@nameU?:[^"]*)"/g,
		(all, head: string, attribute: string, source: string) => {
			const text = unescapeAttr(source);
			const address = /^"((?:[^"]|"")*)"$/.exec(text)?.[1]?.replaceAll('""', '"');
			let next: string | undefined;
			if (attribute === 'V') next = fill(text);
			else if (address === undefined) next = mapFormula(text, (_list, name) => fill(name), fill);
			else {
				const filled = fill(address);
				next = filled === undefined ? undefined : `"${quoted(filled)}"`;
			}
			return next === undefined ? all : `${head}"${escapeValue(next)}"`;
		},
	);
}
/** The same for an entry of a version, to show it. */
export const plainNames = (value: Value, { nameOf }: ScopeNames): Value =>
	typeof value === 'object' && value.xml !== undefined
		? { ...value, xml: fillNames(value.xml, nameOf) }
		: value;

/** What the names that `name` gets when it is taken begin with, and the number they go on from. */
export function countedFrom(name: string): { start: string; number: number } {
	const number = trailingNumber(name);
	return number
		? { start: name.slice(0, -number.length), number: Number(number) }
		: { start: `${name}.`, number: 1 };
}

type Names = [attribute: string, name: string][];
interface Source {
	entries: ReadonlyMap<string, Value>;
	names: ScopeNames;
}
/**
 * Gives pages, masters and styles that ended up with one name another, and returns the names that
 * they have then. What was there keeps its name before what was renamed, and that before what was
 * added; else the stored version (the first) goes before the one on this device. Two of one name in
 * one of the files stay as they are.
 */
export function separateNames(
	nodes: Nodes,
	versions: readonly [stored: Source, own: Source, opened: Source],
): NameOf {
	const [stored, , opened] = versions;
	const items = [...nodes].flatMap(([node, paths]) => {
		const source = paths.get('@Name');
		if (typeof source !== 'string' || (!isScope(node) && !node.startsWith('style:'))) return [];
		const key = keyOf(node, '@Name');
		const isKept = opened.entries.get(key) === source;
		const isStored = stored.entries.get(key) === source;
		const rank = !opened.entries.has(presenceOf(node))
			? 3 + Number(isMine(node))
			: isKept
				? 0
				: isStored
					? 1
					: 2;
		return [{ node, rank, names: JSON.parse(source) as Names }];
	});
	/** Any name of a page is one to every other; a master or a style can share a local name. */
	const spaceOf = (node: string, key: string, name: string): string => {
		const list = listOf(node);
		return `${list} ${list === 'Pages' ? '' : key} ${name.toLowerCase()}`;
	};
	const isName = (key: string): key is NameKey => key === 'Name' || key === 'NameU';
	const wanted = new Set(
		items.flatMap(({ node, names }) =>
			names.filter(([key]) => isName(key)).map(([key, name]) => spaceOf(node, key, name)),
		),
	);
	const owners = new Map<string, string[]>();
	const hasIn = ({ entries }: Source, node: string, space: string): boolean => {
		const names = entries.get(keyOf(node, '@Name'));
		return (
			typeof names === 'string' &&
			(JSON.parse(names) as Names).some(
				([key, name]) => isName(key) && spaceOf(node, key, name) === space,
			)
		);
	};
	const final = new Map<string, Partial<Record<NameKey, string>>>();
	for (const { node, names } of items.sort((a, b) => a.rank - b.rank)) {
		const given = new Map<string, string>();
		const isTaken = (key: string, name: string): boolean => {
			const space = spaceOf(node, key, name);
			return (owners.get(space) ?? []).some(
				(owner) => !versions.some((file) => hasIn(file, node, space) && hasIn(file, owner, space)),
			);
		};
		for (const pair of names) {
			const [key, name] = pair;
			if (!isName(key) || !isTaken(key, name)) continue;
			let next = given.get(name);
			if (next === undefined) {
				const { start, number } = countedFrom(name);
				let n = number;
				do next = `${start}${++n}`;
				while (KEYS.some((other) => wanted.has(spaceOf(node, other, next!))));
				given.set(name, next);
				for (const other of KEYS) wanted.add(spaceOf(node, other, next));
			}
			pair[1] = next;
		}
		const own: Partial<Record<NameKey, string>> = {};
		for (const [key, name] of names) {
			if (!isName(key)) continue;
			own[key] = unescapeAttr(name);
			const space = spaceOf(node, key, name);
			if (!owners.get(space)?.includes(node))
				owners.set(space, [...(owners.get(space) ?? []), node]);
		}
		final.set(node, own);
		if (given.size) nodes.get(node)!.set('@Name', JSON.stringify(names));
	}
	return (node, key) => {
		const own = final.get(node);
		if (own) return own[key] ?? own[key === 'Name' ? 'NameU' : 'Name'];
		// What a link means may be gone.
		return versions.map(({ names }) => names.nameOf(node, key)).find((name) => name !== undefined);
	};
}
