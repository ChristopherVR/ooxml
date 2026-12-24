// The form in which a merge of saved drawings compares three packages: one flat map per version,
// from `${node}|${path}` to a value. A node is something that comes and goes as a whole:
//   P, m~M              a page or a master (its scope, as in the shared drawing)
//   P/S, m~M/S          a shape
//   style:Y             a style
//   data:D              a data recordset
//   comment:C           a review comment
//   doc, props, package, macros   what a drawing has once
// Paths inside a node: `#…` for what is not an element (`#tag` says that the node is there), `@…`
// for attributes, and the piece paths of pieces.ts. A page and a master have the pieces of their
// sheet under `sheet/`. Values never name another node by its number: numbers are replaced by
// references (`@…`), and relationships by what they lead to, so that a value means the same in
// every version whatever numbers its author's editor gave out.
import { pieceContent, type PieceEntry } from './pieces';
import { setAttr } from './read-shapes';
import { attrOf, openOf } from './scan';

export type Side = 'base' | 'mine' | 'theirs';
export type Value = string | number | PieceEntry;
export type Entries = Map<string, Value>;

export const keyOf = (node: string, path: string): string => `${node}|${path}`;
export const nodeOf = (key: string): string => key.slice(0, key.indexOf('|'));
export const pathOf = (key: string): string => key.slice(key.indexOf('|') + 1);
/** The entry that says whether a node is there. */
export const presenceOf = (node: string): string => `${node}|#tag`;

export const isShapeNode = (node: string): boolean => node.includes('/');
const ONCE = new Set(['doc', 'props', 'package', 'macros']);
/** A page or a master. */
export const isScope = (node: string): boolean => !/[/:]/.test(node) && !ONCE.has(node);
export const isMaster = (scope: string): boolean => scope.startsWith('m~');
export const scopeOf = (node: string): string =>
	isShapeNode(node) ? node.slice(0, node.indexOf('/')) : node;

/** A reference to a node inside an attribute or a formula-free cell value. */
export const refTo = (node: string): string => `@${node}`;
export const refIn = (value: Value | undefined): string | undefined =>
	typeof value === 'string' && value.startsWith('@') ? value.slice(1) : undefined;

export const textOf = (value: Value | undefined): string =>
	value === undefined
		? ''
		: typeof value === 'object'
			? (value.xml ?? value.open ?? '')
			: String(value);

const ATTRIBUTE = /\s([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
/** The attributes of a tag, still escaped, for a value between double quotes. */
export const attributesOf = (tag: string): [name: string, value: string][] =>
	[...tag.matchAll(ATTRIBUTE)].map((m) => [m[1]!, (m[2] ?? m[3] ?? '').replace(/"/g, '&quot;')]);

/** Who depends on a cell: a note of the program that saved the file, not an edit. */
const DEPENDENTS = /<(?:\w+:)?RefBy\b[^>]*\/>/g;
const contents = new Map<string, string>();
function contentOf(piece: PieceEntry): string {
	const text = piece.xml ?? piece.open ?? '';
	let content = contents.get(text);
	if (content === undefined) {
		content = pieceContent(piece.xml === undefined ? 'open' : 'leaf', text.replace(DEPENDENTS, ''));
		if (contents.size > 20_000) contents.clear();
		contents.set(text, content);
	}
	return content;
}
export const valueIn = (piece: Value | undefined, name = 'V'): string | undefined =>
	typeof piece === 'object' && piece.xml !== undefined
		? attrOf(openOf(piece.xml), name)
		: undefined;

/** Two cells with one formula whose values differ by how a number was rounded. */
function onlyRounded(a: PieceEntry, b: PieceEntry): boolean {
	const [x, y] = [valueIn(a), valueIn(b)].map((v) => (v ? Number(v) : Number.NaN)) as [
		number,
		number,
	];
	if (!(Math.abs(x - y) <= 1e-9 * Math.max(1, Math.abs(x), Math.abs(y)))) return false;
	const plain = (piece: PieceEntry) => setAttr(piece.xml!, 'V', '');
	return contentOf({ pos: 0, xml: plain(a) }) === contentOf({ pos: 0, xml: plain(b) });
}

/** Whether two versions have the same at an entry; its place among others is not part of it. */
export function sameValue(a: Value | undefined, b: Value | undefined): boolean {
	if (a === b) return true;
	if (typeof a !== 'object' || typeof b !== 'object') return false;
	if (a.xml === b.xml && a.open === b.open) return true;
	if (contentOf(a) === contentOf(b)) return true;
	return a.xml !== undefined && b.xml !== undefined && onlyRounded(a, b);
}

/** The path of the row or section that holds a piece, or none for the sheet or shape itself. */
export function containerOf(path: string): string | undefined {
	const parts = path.split('/');
	const least = parts[0] === 'sheet' ? 3 : 2;
	if (path.startsWith('#') || path.startsWith('@') || parts.length <= least) return undefined;
	return parts.slice(0, -2).join('/');
}
