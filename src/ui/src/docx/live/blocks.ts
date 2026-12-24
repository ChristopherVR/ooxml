// Which blocks of the open document are which blocks of a later version of it. The ids say nothing
// about that: they are the places in the file each was read from. Told from the text instead, and
// the version's blocks then take the ids of the open document (`namesFor`).
import { forEachBlock, type DocumentModel } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { alignItems } from './pairs';

/** A child of the open node that is still there, and its own children that are. */
export interface NodePair {
	a: number;
	b: number;
	/** For a table, a row and a cell. */
	inner?: NodePair[];
}

const isBlock = (node: ProseMirrorNode) =>
	node.type.name === 'paragraph' || node.type.name === 'table';

/** What a node reads as: its kind, its text and the kinds of its objects. */
const textOf = (node: ProseMirrorNode): string =>
	`${node.type.name}|${node.textBetween(0, node.content.size, '\n', (leaf) => `\u0000${leaf.type.name}\u0000`)}`;

const childrenOf = (node: ProseMirrorNode): ProseMirrorNode[] =>
	Array.from({ length: node.childCount }, (_, index) => node.child(index));

/** Rows are the same row only with the same cells in it. */
function sameCells(a: ProseMirrorNode, b: ProseMirrorNode): boolean {
	if (a.childCount !== b.childCount) return false;
	for (let i = 0; i < a.childCount; i++)
		for (const name of ['colspan', 'rowspan'])
			if (a.child(i).attrs[name] !== b.child(i).attrs[name]) return false;
	return true;
}

/** The children of `b` that are children of `a`, in order: blocks, rows, cells or cell content. */
export function pairNodes(a: ProseMirrorNode, b: ProseMirrorNode): NodePair[] {
	const [left, right] = [childrenOf(a), childrenOf(b)];
	const isRow = a.type.name === 'tableRow';
	const pairs = isRow
		? left.map((_, index) => [index, index] as const)
		: alignItems(left.map(textOf), right.map(textOf), (i, j) => {
				const [x, y] = [left[i]!, right[j]!];
				return x.type === y.type && (x.type.name !== 'tableRow' || sameCells(x, y));
			});
	return pairs.flatMap(([i, j]) => {
		const [x, y] = [left[i]!, right[j]!];
		if (x.type.name === 'tableRow' && !sameCells(x, y)) return [];
		const isContainer = ['table', 'tableRow', 'tableCell'].includes(x.type.name);
		return [{ a: i, b: j, ...(isContainer && { inner: pairNodes(x, y) }) }];
	});
}

/**
 * New ids for the blocks of `model`, which `b` shows: those of the blocks of `a` they are, and for
 * all others ids that no block had before (`suffix` is used once), so that undoing an older edit
 * never finds its paragraph's id on another one.
 */
export function namesFor(
	model: DocumentModel,
	a: ProseMirrorNode,
	b: ProseMirrorNode,
	pairs: readonly NodePair[],
	suffix: string,
): Map<string, string> {
	const names = new Map<string, string>();
	const used = new Set<string>();
	const name = (from: unknown, to: unknown) => {
		if (typeof from !== 'string' || typeof to !== 'string' || !from || !to) return;
		if (names.has(from) || used.has(to)) return;
		names.set(from, to);
		used.add(to);
	};
	const hidden: [unknown, unknown][] = [];
	const visit = (x: ProseMirrorNode, y: ProseMirrorNode, children: readonly NodePair[]) => {
		for (const pair of children) {
			const [left, right] = [x.child(pair.a), y.child(pair.b)];
			if (isBlock(left)) name(right.attrs.id, left.attrs.id);
			// The cells a merged cell goes on through are only named in it.
			hidden.push([right.attrs.continueKeys, left.attrs.continueKeys]);
			if (pair.inner) visit(left, right, pair.inner);
		}
	};
	visit(a, b, pairs);
	for (const [from, to] of hidden) {
		const [left, right] = [keysIn(from), keysIn(to)];
		if (left.length === right.length) left.forEach((key, index) => name(key, right[index]));
	}
	forEachBlock(model.blocks, ({ id }) => name(id, id + suffix));
	return names;
}

function keysIn(value: unknown): string[] {
	if (typeof value !== 'string') return [];
	try {
		const keys: unknown = JSON.parse(value);
		return Array.isArray(keys) ? keys.map(String) : [];
	} catch {
		return [];
	}
}
