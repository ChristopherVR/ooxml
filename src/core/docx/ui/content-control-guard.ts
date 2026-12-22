// Enforces content control lock settings, routes typing and deleting into controls, and keeps
// verbatim properties from another page out of pasted controls.
import { isHistoryTransaction } from 'prosemirror-history';
import type { Mark, Node as ProseMirrorNode } from 'prosemirror-model';
import { Plugin, type EditorState, type Transaction } from 'prosemirror-state';
import {
	AddMarkStep,
	AttrStep,
	RemoveMarkStep,
	ReplaceAroundStep,
	ReplaceStep,
} from 'prosemirror-transform';
import { isContentControlLocked, type ContentControl } from '../content-control-model';
import {
	controlEditSteps,
	deleteToPlaceholder,
	pasteInCell,
	typeOverPlaceholder,
} from './content-control-commands';
import { editControlRanges } from './content-control-ranges';
import { changesFormattingOnly } from './content-control-formatting';
import { controlOccurrences, type Occurrence } from './content-control-occurrences';
import { nodeControlOf, otherControlSourcesOf, pastedControlSlice } from './content-control-paste';
import { controlSourcesOf, pastedControlSources } from './content-control-sources';
import { rowControlOf, type RowControlSpan } from './content-control-rows';
import {
	controlsOf,
	controlsOfMark,
	everyControlSpan,
	withControls,
	type ControlSpan,
} from './content-control-spans';
import { removeEditedTemporaryControls } from './content-control-temporary';
import { subtreeSome } from './subtree-some';

/** Remote collaboration transactions are applied as they arrive; the guard only filters local edits. */
const isRemote = (tr: Transaction): boolean => tr.getMeta('y-sync$') !== undefined;

type RangeStep = ReplaceStep | ReplaceAroundStep | AddMarkStep | RemoveMarkStep;
const isRangeStep = (step: unknown): step is RangeStep =>
	step instanceof ReplaceStep ||
	step instanceof ReplaceAroundStep ||
	step instanceof AddMarkStep ||
	step instanceof RemoveMarkStep;

/**
 * Whether two controls are one control: the same id, kind and lock, whatever state they hold (a
 * check box's checked state, a picked entry, a placeholder shown).
 */
function sameControl(left: unknown, right: unknown): boolean {
	const [a, b] = [left ?? null, right ?? null] as (Partial<ContentControl> | null)[];
	if (!a || !b) return a === b;
	return a.id === b.id && a.kind === b.kind && (a.lock ?? null) === (b.lock ?? null);
}

/**
 * Whether `step` only gives the node it covers other attributes, its control still that control,
 * in one step over the whole node (`setNodeMarkup`: a table's properties, a cell's shading, a
 * paragraph's alignment, undoing a command on a cell control): the new node is empty and takes the
 * old one's content, so the node, what it holds and its control stay.
 */
function changesAttributesOnly(step: RangeStep, doc: ProseMirrorNode): boolean {
	if (!(step instanceof ReplaceAroundStep)) return false;
	const { from, to, gapFrom, gapTo, insert, slice } = step;
	const node = doc.nodeAt(from);
	const next = slice.content.firstChild;
	return (
		insert === 1 &&
		gapFrom === from + 1 &&
		gapTo === to - 1 &&
		slice.openStart === 0 &&
		slice.openEnd === 0 &&
		slice.content.childCount === 1 &&
		node !== null &&
		next !== null &&
		!node.isLeaf &&
		next.content.size === 0 &&
		node.nodeSize === to - from &&
		next.type === node.type &&
		sameControl(nodeControlOf(node)?.value, nodeControlOf(next)?.value)
	);
}

/** Whether two controls have one id: the same control, whatever kind and lock either holds. */
function sameId(left: unknown, right: unknown): boolean {
	const id = (left as { id?: unknown } | null)?.id;
	return typeof id === 'string' && id === (right as { id?: unknown } | null)?.id;
}

/** Whether `mark` puts text in the inline control `control`. */
const isMarkOf = (mark: Mark, control: ContentControl): boolean =>
	controlsOfMark(mark).some((held) => sameControl(held, control));

/** Whether `node` holds the control of `span`: an inline one among its own, another as its node's. */
function holdsControl(
	node: ProseMirrorNode,
	span: ControlSpan | RowControlSpan,
	same = sameControl,
): boolean {
	if (span.level === 'inline') return controlsOf(node).some((held) => same(held, span.control));
	const held = nodeControlOf(node);
	return held?.level === span.level && same(held.value, span.control);
}

/** Whether the content `step` puts in place holds the control of `span` (`same` tells them apart). */
function putsBack(
	step: RangeStep,
	span: ControlSpan | RowControlSpan,
	same = sameControl,
): boolean {
	let found = false;
	if (step instanceof ReplaceStep)
		step.slice.content.descendants((node) => {
			found ||= holdsControl(node, span, same);
			return !found;
		});
	return found;
}

/**
 * Whether `step`, which covers all of `span`, keeps its control. A mark changes no node, so only
 * an inline control's own mark, taken off or replaced by another control's, removes it; content put
 * in place of the control's keeps it when it holds the control: text carrying an inline control's
 * mark, as undoing or redoing a command on it does, or a paragraph, table, row or cell holding a
 * block, row or cell control, as a table rebuilt with another row or sorted paragraphs do.
 */
function keepsControl(step: RangeStep, span: ControlSpan | RowControlSpan): boolean {
	if (step instanceof AddMarkStep)
		return (
			span.level !== 'inline' ||
			step.mark.type.name !== 'contentControl' ||
			isMarkOf(step.mark, span.control)
		);
	if (step instanceof RemoveMarkStep)
		return span.level !== 'inline' || !isMarkOf(step.mark, span.control);
	return putsBack(step, span);
}

/** Whether `step` puts an inline object in other controls, and changes nothing else of it. */
function changesControlsOnly(step: AttrStep, doc: ProseMirrorNode, next: ProseMirrorNode) {
	const [before, after] = [doc, next].map((each) => each.nodeAt(step.pos));
	return (
		step.attr === 'format' &&
		before?.isInline &&
		after &&
		withControls(before, []).eq(withControls(after, []))
	);
}

/** Whether a node is or holds a control of any level (inline, block, cell, table or row). */
const hasControl = subtreeSome(
	(node) =>
		Boolean(node.attrs.contentControl) ||
		Boolean(rowControlOf(node)) ||
		controlsOf(node).length > 0,
);

/** The text of an inline group that is in no control nested in it: those follow their own locks. */
function ownText(
	doc: ProseMirrorNode,
	span: ControlSpan | RowControlSpan,
): { from: number; to: number }[] {
	const parts: { from: number; to: number }[] = [];
	doc.nodesBetween(span.from, span.to, (node, pos) => {
		if (!node.isInline) return true;
		if (controlsOf(node).at(-1)?.id !== span.control.id) return false;
		const last = parts.at(-1);
		if (last?.to === pos) last.to = pos + node.nodeSize;
		else parts.push({ from: pos, to: pos + node.nodeSize });
		return false;
	});
	return parts;
}

/**
 * The locked controls of `doc`, each with the range it holds. A block, row or cell control around
 * several nodes (paragraphs and a table between them, rows, cells) is one, from its first to its
 * last: deleting one of them leaves the control and edits its content.
 */
function lockedControls(doc: ProseMirrorNode): Occurrence[] {
	if (!hasControl(doc)) return [];
	const locked = everyControlSpan(doc).filter((span) => span.control.lock);
	const inline = locked.filter((span) => span.level === 'inline');
	return [
		...inline.flatMap((span) =>
			(span.control.kind === 'group' ? ownText(doc, span) : [span]).map(({ from, to }) => ({
				key: '',
				spans: [span],
				from,
				to,
			})),
		),
		...controlOccurrences(
			doc,
			locked.filter((span) => span.level !== 'inline'),
			[],
		),
	];
}

// Several calculated fields can consult the same immutable editor document
// on one field exit. Only walk its controls once for that version.
const locksByDocument = new WeakMap<ProseMirrorNode, readonly Occurrence[]>();
function locksFor(doc: ProseMirrorNode): readonly Occurrence[] {
	const known = locksByDocument.get(doc);
	if (known) return known;
	const locks = lockedControls(doc);
	locksByDocument.set(doc, locks);
	return locks;
}

/**
 * Whether a step breaks a lock. `contentLocked` forbids editing what is inside the control (it can
 * still be deleted whole); `sdtLocked` forbids deleting the control (its content stays editable).
 * Changing a node's attributes (a form field's data, the formatting of a picture) edits that node.
 * Undo and redo (`history`) may take a control away whole, as undoing the paste that brought it
 * does; they are held to content locks as any other step is. With `formatting`, a step that only
 * changes run formatting (`changesFormattingOnly`) is not an edit: it changes no text and no control.
 * `own` says which steps are the control's own edit and are not judged.
 */
export function violatesControlLock(
	tr: Transaction,
	state: EditorState,
	history = false,
	formatting = false,
	own: (step: number) => boolean = () => false,
): boolean {
	if (tr.steps.every((_, index) => own(index))) return false;
	const locked = locksFor(state.doc);
	if (!locked.length) return false;
	return tr.steps.some((step, index) => {
		if (own(index)) return false;
		if (formatting && changesFormattingOnly(step, tr.docs[index]!, tr.docs[index + 1] ?? tr.doc))
			return false;
		const before = tr.mapping.slice(0, index);
		if (step instanceof AttrStep) {
			if (history && changesControlsOnly(step, tr.docs[index]!, tr.docs[index + 1] ?? tr.doc))
				return false;
			return locked.some(
				(occurrence) =>
					isContentControlLocked(occurrence.spans[0]!.control, 'content') &&
					step.pos >= before.map(occurrence.from, 1) &&
					step.pos < before.map(occurrence.to, -1),
			);
		}
		if (!isRangeStep(step)) return false;
		const { from, to } = step as { from: number; to: number };
		const inserts = from === to;
		const kept = changesAttributesOnly(step, tr.docs[index]!);
		return locked.some((occurrence) => {
			const span = occurrence.spans[0]!;
			const spanFrom = before.map(occurrence.from, 1);
			const spanTo = before.map(occurrence.to, -1);
			const removesWhole = !inserts && from <= spanFrom && to >= spanTo;
			const keeps = kept || keepsControl(step, span);
			// A step over all of it that puts it back as another control of its id (another kind or
			// lock, as undoing a pick does after a change outside the history locked it) changes the
			// locked control, which only its own commands do.
			if (removesWhole && !keeps && putsBack(step, span, sameId)) return true;
			if (isContentControlLocked(span.control, 'control') && removesWhole && !keeps && !history)
				return true;
			// Deleting a control is not editing what it holds; a step over all of it that keeps the
			// control is, formatting included.
			if (!isContentControlLocked(span.control, 'content') || (removesWhole && !keeps))
				return false;
			// Other attributes for one node edit that node alone: the control's own node or one in it.
			if (kept) return from >= spanFrom && from < spanTo;
			// A block or cell control's own boundary tokens are not its content, and every
			// position between them (the ends of its text included) is inside it.
			if (span.level !== 'inline') {
				const innerFrom = spanFrom + 1;
				const innerTo = spanTo - 1;
				return inserts ? from >= innerFrom && from <= innerTo : from < innerTo && to > innerFrom;
			}
			if (!inserts) return from < spanTo && to > spanFrom;
			// An insertion at a tagged edge is inside when it carries that control's mark.
			if (span.control.appearance === 'tags' && keeps && (from === spanFrom || from === spanTo))
				return true;
			return from > spanFrom && from < spanTo;
		});
	});
}

/**
 * `formatting` lets run formatting into content-locked controls (`contentLockAllowsFormatting`): an
 * opt-in departure from the lock, which otherwise refuses every change to what the control holds.
 */
export function contentControlPlugin(formatting: () => boolean = () => false): Plugin {
	// The verbatim properties of controls a copy, cut or drag in this editor took: a paste keeps them.
	const copied = new Set<string>();
	return new Plugin({
		filterTransaction: (tr, state) =>
			!tr.docChanged ||
			isRemote(tr) ||
			!violatesControlLock(
				tr,
				state,
				isHistoryTransaction(tr),
				formatting(),
				controlEditSteps(tr, 'locks'),
			),
		appendTransaction: removeEditedTemporaryControls,
		props: {
			transformCopied: (slice) => {
				for (const source of controlSourcesOf(slice)) copied.add(source);
				for (const source of otherControlSourcesOf(slice)) copied.add(source);
				return slice;
			},
			transformPasted: (slice, view, plain) =>
				view
					? pastedControlSlice(
							pastedControlSources(slice, view.state.doc, copied),
							view,
							plain,
							copied,
						)
					: slice,
			handlePaste: (view, _event, slice) => {
				if (!view.editable) return false;
				const result =
					view.state.selection.ranges.length > 1
						? editControlRanges(view.state, slice)
						: pasteInCell(view.state, slice);
				if (result === 'blocked') return true;
				if (!result) return false;
				// As ProseMirror marks its own paste.
				view.dispatch(result.scrollIntoView().setMeta('paste', true).setMeta('uiEvent', 'paste'));
				return true;
			},
			handleTextInput: (view, from, to, text) => {
				if (!view.editable) return false;
				// `from` and `to` are the first of several ranges: those are typed over together.
				const result =
					view.state.selection.ranges.length > 1
						? editControlRanges(view.state, text)
						: typeOverPlaceholder(view.state, from, text, to);
				if (result === 'blocked') return true;
				if (!result) return false;
				view.dispatch(result);
				return true;
			},
			handleKeyDown: (view, event) => {
				if (!view.editable || (event.key !== 'Backspace' && event.key !== 'Delete')) return false;
				const tr =
					view.state.selection.ranges.length > 1
						? editControlRanges(view.state, '')
						: deleteToPlaceholder(view.state, event.key === 'Backspace' ? 'backward' : 'forward');
				if (tr === 'blocked') return true;
				if (!tr) return false;
				view.dispatch(tr);
				return true;
			},
		},
	});
}
