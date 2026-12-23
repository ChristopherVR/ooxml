// The state of a content control beside its text (a check box's tick, a date, whether it shows its
// placeholder) while an edit of it is a tracked change. The text has revisions; the state has none in
// a file, so the control keeps here what it was, and rejecting those revisions gives it back.
import type { ContentControl, PendingControlEdit } from './content-control-model';
import { placeholderTextOf } from './content-control-edit';
import { documentRevisionBlockLists } from './document-paragraphs';
import type { DocumentModel, Paragraph } from './model';

type ControlState = PendingControlEdit['before'];
const STATE = ['checked', 'fullDate', 'showingPlaceholder'] as const;
/** The most revisions one pending edit names. */
const MAX_REVISIONS = 1000;

export function controlState(control: ContentControl): ControlState {
	const { checked, fullDate, showingPlaceholder } = control;
	return {
		...(checked !== undefined && { checked }),
		...(fullDate !== undefined && { fullDate }),
		...(showingPlaceholder && { showingPlaceholder }),
	};
}

export const sameControlState = (left: ControlState, right: ControlState): boolean =>
	STATE.every((key) => (left[key] || undefined) === (right[key] || undefined));

export function withoutPending(control: ContentControl): ContentControl {
	const { pendingEdit: _pending, ...rest } = control;
	return rest;
}

/** `state` as far as its fields are what a control holds: a co-author's editor can send anything. */
function readState(state: unknown): ControlState | undefined {
	if (!state || typeof state !== 'object') return undefined;
	const { checked, fullDate, showingPlaceholder } = state as Record<string, unknown>;
	return {
		...(typeof checked === 'boolean' && { checked }),
		...(typeof fullDate === 'string' && fullDate.length <= 64 && { fullDate }),
		...(showingPlaceholder === true && { showingPlaceholder }),
	};
}

/** The pending edit of `control`; undefined when it has none, or something else in its place. */
export function pendingEditOf(
	control: ContentControl | null | undefined,
): PendingControlEdit | undefined {
	const pending: unknown = control?.pendingEdit;
	if (!pending || typeof pending !== 'object') return undefined;
	const { revisions, before, after } = pending as Record<string, unknown>;
	const was = readState(before);
	if (!was || !Array.isArray(revisions) || revisions.length > MAX_REVISIONS) return undefined;
	const next = after === 'removed' ? after : readState(after);
	return {
		revisions: revisions.filter((id): id is string => typeof id === 'string'),
		before: was,
		...(next && { after: next }),
	};
}

/** `control` with `pending`, or without one when there is nothing to give back. */
export function withPending(control: ContentControl, pending: PendingControlEdit): ContentControl {
	const rest = withoutPending(control);
	const settled = !pending.after && sameControlState(pending.before, controlState(control));
	return settled || !pending.revisions.length || pending.revisions.length > MAX_REVISIONS
		? rest
		: { ...rest, pendingEdit: pending };
}

/**
 * The control once the last of its revisions is resolved; undefined when it goes. `empty` says
 * that no text is left in it: only then can it show its placeholder.
 */
export function settledControl(
	control: ContentControl,
	pending: PendingControlEdit,
	mode: 'accept' | 'reject',
	empty: boolean,
): ContentControl | undefined {
	const state = mode === 'reject' ? pending.before : (pending.after ?? controlState(control));
	if (state === 'removed') return undefined;
	const {
		checked: _checked,
		fullDate: _fullDate,
		showingPlaceholder: _placeholder,
		...rest
	} = withoutPending(control);
	const { showingPlaceholder, ...values } = state;
	return { ...rest, ...values, ...(showingPlaceholder && empty && { showingPlaceholder }) };
}

type Holder = { contentControl?: ContentControl };

/** Every cell and paragraph of `model` whose control has a pending edit, with its paragraphs. */
function pendingHolders(model: DocumentModel): { holder: Holder; paragraphs: Paragraph[] }[] {
	const found: { holder: Holder; paragraphs: Paragraph[] }[] = [];
	const add = (holder: Holder, paragraphs: Paragraph[]) => {
		if (holder.contentControl?.pendingEdit) found.push({ holder, paragraphs });
	};
	for (const blocks of documentRevisionBlockLists(model))
		for (const block of blocks)
			if (block.type === 'paragraph') add(block, [block]);
			else
				for (const cell of block.rows.flat()) {
					add(cell, cell.paragraphs);
					for (const paragraph of cell.paragraphs) add(paragraph, [paragraph]);
				}
	return found;
}

const hasRevision = (paragraphs: readonly Paragraph[], ids: ReadonlySet<string>): boolean =>
	paragraphs.some(({ runs }) => runs.some(({ revision }) => revision && ids.has(revision.id)));

/** `model`, some revisions of `before` accepted or rejected, with the controls that settles. */
export function settleModelControls(
	before: DocumentModel,
	model: DocumentModel,
	mode: 'accept' | 'reject',
): DocumentModel {
	// Text can lose its revisions in other ways (a cell pasted into another document).
	// What the revisions are is read once: there can be as many controls as paragraphs.
	let known: Set<string> | undefined;
	const revised = (ids: readonly string[]) => {
		known ??= new Set(
			pendingHolders(before).flatMap(({ paragraphs }) =>
				paragraphs.flatMap(({ runs }) => runs.flatMap(({ revision }) => revision?.id ?? [])),
			),
		);
		return ids.some((id) => known!.has(id));
	};
	const settles = ({ holder, paragraphs }: ReturnType<typeof pendingHolders>[number]) => {
		const pending = pendingEditOf(holder.contentControl);
		if (!pending) return undefined;
		const { revisions } = pending;
		return revised(revisions) && !hasRevision(paragraphs, new Set(revisions)) ? pending : undefined;
	};
	if (before === model || !pendingHolders(model).some(settles)) return model;
	const next = structuredClone(model);
	for (const entry of pendingHolders(next)) {
		const { holder, paragraphs } = entry;
		const pending = settles(entry);
		if (!pending) continue;
		const empty = paragraphs.every(({ runs }) =>
			runs.every((run) => run.text === '' && Object.keys(run).length === 1),
		);
		const control = settledControl(holder.contentControl!, pending, mode, empty);
		if (control) holder.contentControl = control;
		else delete holder.contentControl;
		const text = control?.showingPlaceholder && placeholderTextOf(control);
		if (text && paragraphs[0]) paragraphs[0].runs = [{ text, style: 'PlaceholderText' }];
	}
	return next;
}
