// What Track Changes does with a content control's own state. An edit of a control replaces its text,
// which is recorded, and stores what the control is now, which has no revision: a cell's or a
// paragraph's control is an attribute, an inline one a mark on its text.
import type { Node } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import { AddMarkStep, AttrStep, RemoveMarkStep, type Step } from 'prosemirror-transform';
import { removedByEdit } from '../content-control-edit';
import type { ContentControl, PendingControlEdit } from '../content-control-model';
import { controlsOf, setControls, withControls } from './content-control-spans';
import { controlState, withoutPending } from '../content-control-pending';
import { recordControlEdit } from './pending-controls';
import { inlineTextRevision } from './review-inline-revisions';
import type { ReplayMap } from './track-changes-selection';

/** A step that changes only controls, made after `replaces` steps that change content. */
export interface ControlStep {
	step: AttrStep | AddMarkStep | RemoveMarkStep;
	doc: Node;
	replaces: number;
}

const CONTROL_ATTRS = new Set(['contentControl', 'outerContentControls']);

const withoutControl = (properties: unknown): string => {
	const { contentControl: _control, ...rest } = (properties ?? {}) as Record<string, unknown>;
	return JSON.stringify(rest);
};

/** The inline object of an attribute step on `doc`, as the step leaves it. */
const changedObject = (step: AttrStep, node: Node): Node =>
	node.type.create({ ...node.attrs, [step.attr]: step.value }, node.content, node.marks);

/**
 * Whether `step`, made on `doc`, changes the controls of what is there and nothing else, or its
 * comments: text that replaces a control's keeps those, and they have no revision either.
 */
export function changesControl(step: Step, doc: Node): step is ControlStep['step'] {
	if (step instanceof AddMarkStep || step instanceof RemoveMarkStep)
		return ['contentControl', 'comment'].includes(step.mark.type.name);
	if (!(step instanceof AttrStep)) return false;
	if (CONTROL_ATTRS.has(step.attr)) return true;
	const node = doc.nodeAt(step.pos);
	if (step.attr === 'properties')
		return (
			node?.type.name === 'tableRow' &&
			withoutControl(node.attrs.properties) === withoutControl(step.value)
		);
	return (
		step.attr === 'format' &&
		Boolean(node?.isInline) &&
		withControls(node!, []).eq(withControls(changedObject(step, node!), []))
	);
}

/** The inline content of the node at `pos` whose revision is one of `ids`, and whether it is all. */
function contentOf(doc: Node, pos: number, ids: ReadonlySet<string>) {
	const node = doc.nodeAt(pos)!;
	const found: { from: number; to: number }[] = [];
	let all = true;
	node.descendants((child, offset) => {
		if (!child.isInline) return child.type.name !== 'table';
		const from = pos + 1 + offset;
		if (ids.has(inlineTextRevision(child)?.id ?? ''))
			found.push({ from, to: from + child.nodeSize });
		else all = false;
		return false;
	});
	return { found: found.reverse(), all };
}

/**
 * The state of a cell's or paragraph's control at `pos`. A placeholder is no content: one that is
 * typed over goes without a revision, and one that would come back waits while the deleted text is
 * still there, so that rejecting the deletion leaves the control as it was. So does the removal of a
 * control in a cell with its text. What the control was, and what accepting the edit makes of it, is
 * recorded in the control (`pending-controls.ts`).
 */
function setControlState(
	tr: Transaction,
	pos: number,
	step: AttrStep,
	inserted: ReadonlySet<string>,
	deleted: ReadonlySet<string>,
): void {
	const before = tr.doc.nodeAt(pos)!.attrs[step.attr] as ContentControl | null;
	const stored = step.value as ContentControl | null;
	// It was made of the control as it was, whose pending edit is judged again below.
	const after = stored && step.attr === 'contentControl' ? withoutPending(stored) : stored;
	const recorded = new Set([...inserted, ...deleted]);
	if (step.attr === 'contentControl' && after?.showingPlaceholder && !before?.showingPlaceholder) {
		const { found, all } = contentOf(tr.doc, pos, inserted);
		if (!all) {
			for (const { from, to } of found) tr.delete(from, to);
			if (before) wait(tr, pos, before, recorded, controlState(after));
			return;
		}
		const { insertion } = tr.doc.type.schema.marks;
		if (insertion) for (const { from, to } of found) tr.removeMark(from, to, insertion);
	} else if (
		step.attr === 'contentControl' &&
		before?.showingPlaceholder &&
		!after?.showingPlaceholder
	)
		for (const { from, to } of contentOf(tr.doc, pos, deleted).found) tr.delete(from, to);
	else if (step.attr === 'contentControl' && before && !after && !removedByEdit(before)) {
		// The cell's placeholder is no content of it: what is typed over that goes in no such control.
		const cell = tr.doc.resolve(pos).parent.attrs.contentControl as ContentControl | null;
		if (!cell?.showingPlaceholder && contentOf(tr.doc, pos, deleted).found.length) {
			wait(tr, pos, before, recorded, 'removed');
			return;
		}
	}
	const node = tr.doc.nodeAt(pos)!;
	const next =
		step.attr === 'contentControl' && before && after
			? recordControlEdit(node, before, after, recorded)
			: after;
	tr.setNodeAttribute(pos, step.attr, next);
}

/** Leaves the control as it is, with what accepting the deletion of its text makes of it. */
function wait(
	tr: Transaction,
	pos: number,
	control: ContentControl,
	recorded: ReadonlySet<string>,
	after: NonNullable<PendingControlEdit['after']>,
): void {
	const node = tr.doc.nodeAt(pos)!;
	const next = recordControlEdit(node, control, control, recorded, after);
	tr.setNodeAttribute(pos, 'contentControl', next);
}

/**
 * Repeats `steps` on `tr`, the tracked replay of the edit they were part of. `inserted` and `deleted`
 * are the ids of the revisions that replay recorded.
 */
export function replayControlSteps(
	tr: Transaction,
	steps: readonly ControlStep[],
	places: ReplayMap,
	inserted: ReadonlySet<string>,
	deleted: ReadonlySet<string>,
): void {
	const start = tr.steps.length;
	const at = (pos: number, replaces: number, assoc: number) =>
		tr.mapping.slice(start).map(places.map(places.forward(pos, replaces, assoc), assoc), assoc);
	for (const { step, doc, replaces } of steps) {
		if (step instanceof AttrStep) {
			const pos = at(step.pos, replaces, 1);
			const node = tr.doc.nodeAt(pos);
			const was = doc.nodeAt(step.pos);
			if (!node || !was || node.type !== was.type) continue;
			if (step.attr === 'format') setControls(tr, node, pos, controlsOf(changedObject(step, was)));
			else if (step.attr === 'properties') {
				const { contentControl: _old, ...rest } = node.attrs.properties ?? {};
				const control = step.value?.contentControl as unknown;
				tr.setNodeAttribute(pos, 'properties', {
					...rest,
					...(control ? { contentControl: control } : {}),
				});
			} else setControlState(tr, pos, step, inserted, deleted);
			continue;
		}
		const [from, to] = [at(step.from, replaces, 1), at(step.to, replaces, -1)];
		if (from >= to) continue;
		if (step instanceof AddMarkStep) tr.addMark(from, to, step.mark);
		else tr.removeMark(from, to, step.mark);
	}
}
