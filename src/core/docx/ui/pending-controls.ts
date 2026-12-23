// The tracked edits of a cell's or paragraph's control in the editor (`content-control-pending.ts`):
// recording what the control was, and giving it back, or leaving it, once the text is resolved.
import type { Node } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import { placeholderTextOf } from '../content-control-edit';
import type { ContentControl, PendingControlEdit } from '../content-control-model';
import {
	controlState,
	pendingEditOf,
	settledControl,
	withPending,
} from '../content-control-pending';
import { CONTROL_EDIT_META, PLACEHOLDER_STYLE } from './content-control-commands';
import { markGenerated } from './generated-formatting';
import { inlineTextRevision } from './review-inline-revisions';

/** The revisions of the text of `node`, a cell's nested tables left out, and whether it has any text. */
function revisionsIn(node: Node): { ids: Set<string>; empty: boolean } {
	const ids = new Set<string>();
	let empty = true;
	node.descendants((child) => {
		if (!child.isInline) return child.type.name !== 'table';
		empty = false;
		const id = inlineTextRevision(child)?.id;
		if (id !== undefined) ids.add(String(id));
		return false;
	});
	return { ids, empty };
}

/**
 * `control`, now in `node`, which was `before` until an edit recorded as `recorded`. A further edit
 * of a change still pending keeps what the control was before the first.
 */
export function recordControlEdit(
	node: Node,
	before: ContentControl,
	control: ContentControl,
	recorded: ReadonlySet<string>,
	after?: PendingControlEdit['after'],
): ContentControl {
	const { ids } = revisionsIn(node);
	const earlier = pendingEditOf(before);
	const live = earlier?.revisions.filter((id) => ids.has(id)) ?? [];
	return withPending(control, {
		revisions: [...new Set([...live, ...[...ids].filter((id) => recorded.has(id))])],
		before: earlier && live.length ? earlier.before : controlState(before),
		...(after && { after }),
	});
}

/** Finishes the edits whose revisions `tr`, made on `before`, resolved the last of. */
export function settlePendingControls(
	before: Node,
	tr: Transaction,
	mode: 'accept' | 'reject',
): void {
	const held: { pos: number; id: string; revisions: string[] }[] = [];
	before.descendants((node, pos) => {
		const control = node.attrs.contentControl as ContentControl | null | undefined;
		const revisions = pendingEditOf(control)?.revisions;
		if (control && revisions?.length) {
			const { ids } = revisionsIn(node);
			const live = revisions.filter((id) => ids.has(id));
			if (live.length) held.push({ pos, id: control.id, revisions: live });
		}
		return !node.isTextblock;
	});
	if (!held.length) return;
	const own = new Set<number>();
	const resolved = tr.steps.length;
	// From the end, a paragraph before its cell: what goes in moves nothing that is still to be read.
	for (const { pos: old, id, revisions } of held.reverse()) {
		const at = tr.mapping.slice(0, resolved).mapResult(old, 1);
		if (at.deleted) continue;
		const node = tr.doc.nodeAt(at.pos);
		const control = node?.attrs.contentControl as ContentControl | null | undefined;
		const pending = pendingEditOf(control);
		if (!node || !control || !pending || control.id !== id) continue;
		const { ids, empty } = revisionsIn(node);
		if (revisions.some((revision) => ids.has(revision))) continue;
		const next = settledControl(control, pending, mode, empty);
		own.add(tr.steps.length);
		tr.setNodeAttribute(at.pos, 'contentControl', next ?? null);
		if (next?.showingPlaceholder) insertPlaceholder(tr, at.pos, next, own);
	}
	if (own.size) tr.setMeta(CONTROL_EDIT_META, { steps: own });
}

/** Puts the placeholder of `control` in its first paragraph, all of whose text is gone. */
function insertPlaceholder(
	tr: Transaction,
	pos: number,
	control: ContentControl,
	own: Set<number>,
): void {
	const { schema } = tr.doc.type;
	const text = placeholderTextOf(control);
	const holder = tr.doc.nodeAt(pos)!;
	let start = holder.isTextblock ? pos + 1 : -1;
	if (start < 0)
		holder.forEach((child, offset) => {
			if (start < 0 && child.isTextblock) start = pos + 1 + offset + 1;
		});
	if (start < 0 || !text) return;
	const style = schema.marks.characterStyle?.create({ id: PLACEHOLDER_STYLE });
	const node = schema.text(text, style ? [style] : []);
	markGenerated(tr, node);
	own.add(tr.steps.length);
	tr.insert(start, node);
}
