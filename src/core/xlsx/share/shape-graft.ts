// Someone else's change to a shape of this peer's file goes onto the markup the file has, so what
// a room does not carry (a macro, a link, connection ids, extensions) stays with the shape here.
import { elements, parseXml, type XmlElement } from '../../xml/index';
import { shapeGrammar } from './shape-grammar';
import {
	takenAttributes,
	takenChildren,
	treeOf,
	treeXml,
	type Taken,
	type Tree,
} from './shape-tree';

/** Children the grammar leaves out whose place among the others is known: these may stay. */
const KEPT = new Set(
	(
		'xfrm extLst hlinkClick hlinkHover hlinkMouseOver stCxn endCxn ' +
		'geoCache clrMapOvr fmtOvrs printSettings userShapes'
	).split(' '),
);

const same = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b);

const built = (tree: Tree, like: XmlElement): XmlElement =>
	like.ownerDocument.importNode(parseXml(treeXml(tree, true)).documentElement, true) as XmlElement;

/**
 * Makes `element` say what `tree` says and keeps the rest of it. False when that cannot be done
 * in place: the shape is then the one of the room.
 */
export function graft(element: XmlElement, rule: string, tree: Tree): boolean {
	const [, attrs, ...content] = tree;
	if (rule.startsWith('m:') || rule === 'a14:m' || rule === 'blip')
		return same(
			treeOf(element, rule).slice(rule === 'blip' ? 2 : 1),
			tree.slice(rule === 'blip' ? 2 : 1),
		);
	const next = attrs || {};
	const before = takenAttributes(element, rule);
	for (const name of Object.keys(before))
		if (!Object.hasOwn(next, name)) element.removeAttribute(name);
	for (const [name, value] of Object.entries(next))
		if (before[name] !== value) element.setAttribute(name, value);
	if (shapeGrammar().rules.get(rule)?.text) {
		element.textContent = typeof content[0] === 'string' ? content[0] : '';
		return true;
	}
	const old = takenChildren(element, rule);
	const want = content as Tree[];
	const equal = (a: Taken | undefined, b: Tree | undefined): boolean =>
		!!a &&
		!!b &&
		same(
			treeOf(a.element, a.rule, () => undefined, a.name),
			withoutHash(b),
		);
	let start = 0;
	while (start < old.length && start < want.length && equal(old[start], want[start])) start++;
	let end = 0;
	while (
		end < old.length - start &&
		end < want.length - start &&
		equal(old[old.length - 1 - end], want[want.length - 1 - end])
	)
		end++;
	if (start + end === old.length && old.length === want.length) return true;
	const taken = new Set(old.map((entry) => entry.element));
	const others = elements(element).filter((child) => !taken.has(child));
	if (others.some((child) => !KEPT.has(child.localName))) return false;
	let last = old[start - 1]?.element ?? others.find((child) => child.localName === 'xfrm');
	const add = (tree: Tree): void => {
		const node = built(tree, element);
		element.insertBefore(node, last ? last.nextSibling : element.firstChild);
		last = node;
	};
	const count = Math.max(old.length, want.length) - start - end;
	for (let n = 0; n < count; n++) {
		const from = n < old.length - start - end ? old[start + n] : undefined;
		const to = n < want.length - start - end ? want[start + n] : undefined;
		if (from && to && from.name === to[0]) {
			if (!graft(from.element, from.rule, to)) return false;
			last = from.element;
			continue;
		}
		if (to) add(to);
		if (from) element.removeChild(from.element);
	}
	return true;
}

/** The tree as `treeOf` reads it without the pictures of fills, which the caller compares. */
function withoutHash(tree: Tree): Tree {
	const [name, attrs, ...content] = tree;
	if (name === 'blip') return [name, 0, ...content];
	return [
		name,
		attrs,
		...content.map((child) => (typeof child === 'string' ? child : withoutHash(child))),
	];
}
