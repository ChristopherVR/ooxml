import type { Node as ProseMirrorNode, ResolvedPos } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import {
	AddMarkStep,
	AddNodeMarkStep,
	AttrStep,
	RemoveMarkStep,
	RemoveNodeMarkStep,
	ReplaceAroundStep,
	ReplaceStep,
} from 'prosemirror-transform';
import { nodeControlOf } from './content-control-paste';
import type { ContentControl } from '../content-control-model';
import { controlsOf, controlsOfMark } from './content-control-spans';
import { jsonOf } from './json-values';

const isTagged = (value: unknown): boolean =>
	!!value && typeof value === 'object' && 'appearance' in value && value.appearance === 'tags';

function holdsControl(node: ProseMirrorNode, tagsOnly: boolean): boolean {
	const held = [nodeControlOf(node)?.value, ...controlsOf(node)];
	return held.some(tagsOnly ? isTagged : Boolean);
}

const sameChain = (left: readonly ContentControl[], right: readonly ContentControl[]): boolean =>
	left === right || jsonOf(left) === jsonOf(right);

/** A plain paragraph can separate two parts of one block control, even across a table. */
function besideBlockControl($pos: ResolvedPos, dir: -1 | 1): boolean {
	for (let depth = $pos.depth; depth >= 0; depth--) {
		const parent = $pos.node(depth);
		const start = dir < 0 ? $pos.index(depth) - 1 : $pos.indexAfter(depth);
		for (let i = start; i >= 0 && i < parent.childCount; i += dir) {
			const node = parent.child(i);
			if (nodeControlOf(node)?.value) return true;
			if (node.isTextblock) break;
		}
	}
	return false;
}

/** Text typed inside a single mark leaves both of its boundaries intact. */
function textEditChangesControls(doc: ProseMirrorNode, step: ReplaceStep): boolean | undefined {
	const { from, to, slice } = step;
	if (slice.openStart || slice.openEnd) return undefined;
	const $from = doc.resolve(from);
	const $to = doc.resolve(to);
	if (!$from.parent.isTextblock || !$from.sameParent($to)) return undefined;
	const left = controlsOf($from.nodeBefore);
	const right = controlsOf($to.nodeAfter);
	let textOnly = true;
	let insertedControl = false;
	let extendsControl = from === to && left.length > 0 && sameChain(left, right);
	slice.content.forEach((node) => {
		textOnly &&= node.isText;
		const chain = controlsOf(node);
		insertedControl ||= chain.length > 0;
		extendsControl &&= sameChain(chain, left);
	});
	if (!textOnly) return undefined;
	if (extendsControl) return false;
	let changed = insertedControl || (left.length > 0 && right.length > 0);
	if (from < to)
		doc.nodesBetween(from, to, (node) => {
			changed ||= controlsOf(node).length > 0;
			return !changed;
		});
	return changed;
}

function replacementChangesControls(
	doc: ProseMirrorNode,
	step: ReplaceStep | ReplaceAroundStep,
	hasTags: boolean,
): boolean {
	if (hasTags && step instanceof ReplaceStep) {
		// A whole-document replacement, such as Yjs sync, invalidates the existing positions.
		if (step.from === 0 && step.to === doc.content.size) return true;
		const textEdit = textEditChangesControls(doc, step);
		if (textEdit !== undefined) return textEdit;
	}

	let found = false;
	step.slice.content.descendants((node) => {
		found ||= holdsControl(node, !hasTags);
		return !found;
	});
	if (found || !hasTags) return found;

	const { from, to } = step;
	doc.nodesBetween(from, to, (node) => {
		found ||= holdsControl(node, false);
		return !found;
	});
	if (found) return true;
	const $from = doc.resolve(from);
	const $to = doc.resolve(to);
	// An inserted inline atom can separate two marked runs without replacing either.
	return (
		controlsOf($from.nodeBefore).length > 0 ||
		controlsOf($to.nodeAfter).length > 0 ||
		besideBlockControl($from, -1) ||
		besideBlockControl($to, 1)
	);
}

/** Whether mapping tag positions alone can miss an added, removed or regrouped control. */
export function changesContentControlTags(tr: Transaction, hasTags: boolean): boolean {
	return tr.steps.some((step, index) => {
		const before = tr.docs[index];
		if (!before) return false;
		if (
			step instanceof AddMarkStep ||
			step instanceof RemoveMarkStep ||
			step instanceof AddNodeMarkStep ||
			step instanceof RemoveNodeMarkStep
		) {
			return (
				step.mark.type.name === 'contentControl' &&
				(hasTags || controlsOfMark(step.mark).some(isTagged))
			);
		}
		if (step instanceof AttrStep) {
			const after = tr.docs[index + 1] ?? tr.doc;
			const oldNode = before.nodeAt(step.pos);
			const newNode = after.nodeAt(step.pos);
			if (!oldNode || !newNode) return false;
			const previous = nodeControlOf(oldNode)?.value;
			const next = nodeControlOf(newNode)?.value;
			const [was, now] = [controlsOf(oldNode), controlsOf(newNode)];
			if (!sameChain(was, now)) return hasTags || now.some(isTagged);
			return previous !== next && (hasTags || isTagged(next));
		}
		return (
			(step instanceof ReplaceStep || step instanceof ReplaceAroundStep) &&
			replacementChangesControls(before, step, hasTags)
		);
	});
}
