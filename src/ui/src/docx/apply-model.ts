// `applyDocumentModel`: a new model shown as one change of the document on screen, so the selection,
// the undo history of the user's own edits, the scroll position and the print layout's page and
// zoom stay.
import type { DocumentModel } from 'ooxml-core/docx';
import { CONTROL_EDIT_META, sameJson, trackChangesPluginKey } from 'ooxml-core/docx/ui';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import type { EditorCore } from './editor-core';
import { modelToDoc } from './model-adapter';

const incomingModels = new WeakMap<Transaction, DocumentModel>();

/** `model` is what `transaction` shows: it supplies what the editor's nodes do not hold. */
export const recordIncomingModel = (transaction: Transaction, model: DocumentModel): void =>
	void incomingModels.set(transaction, model);

/** Read only after ProseMirror has accepted the transaction against the mounted model. */
export const modelForAcceptedEdit = (transaction: Transaction): DocumentModel | undefined =>
	incomingModels.get(transaction);

/** Whether two document attributes hold the same value (objects of the same members are). */
export function sameAttr(left: unknown, right: unknown): boolean {
	if (left === right) return true;
	if (!left || !right || typeof left !== 'object' || typeof right !== 'object')
		return sameJson(left, right);
	const a = Object.entries(left);
	const b = right as Record<string, unknown>;
	// The style catalogs are a new object per model around the same catalogs: no serialising then.
	if (a.length === Object.keys(b).length && a.every(([key, value]) => b[key] === value))
		return true;
	return sameJson(left, right);
}

interface Gap {
	fromA: number;
	toA: number;
	fromB: number;
	toB: number;
}

/**
 * The ranges of top-level blocks of `a` that `b` replaces, in order: every block of `b` equal to a
 * later block of `a` is that block, so a paragraph between two changed ones stays as it is.
 */
function gapsBetween(a: ProseMirrorNode, b: ProseMirrorNode): Gap[] {
	const blocks: { node: ProseMirrorNode; from: number; to: number }[] = [];
	a.forEach((node, from) => blocks.push({ node, from, to: from + node.nodeSize }));
	const gaps: Gap[] = [];
	let next = 0;
	let fromA = 0;
	let fromB = 0;
	b.forEach((node, from) => {
		let match = next;
		while (match < blocks.length && !blocks[match]!.node.eq(node)) match++;
		const kept = blocks[match];
		if (!kept) return;
		if (kept.from > fromA || from > fromB) gaps.push({ fromA, toA: kept.from, fromB, toB: from });
		next = match + 1;
		fromA = kept.to;
		fromB = from + node.nodeSize;
	});
	const [endA, endB] = [a.content.size, b.content.size];
	if (endA > fromA || endB > fromB) gaps.push({ fromA, toA: endA, fromB, toB: endB });
	return gaps;
}

/** Replaces, in `gap`, only the range where the blocks of `a` and `b` differ. */
function replaceGap(tr: Transaction, a: ProseMirrorNode, b: ProseMirrorNode, gap: Gap): void {
	const left = a.slice(gap.fromA, gap.toA).content;
	const right = b.slice(gap.fromB, gap.toB).content;
	const start = left.findDiffStart(right);
	if (start === null) return;
	let { a: endA, b: endB } = left.findDiffEnd(right)!;
	// Repeated content can make the end overlap the start: move both ends past it.
	const overlap = start - Math.min(endA, endB);
	if (overlap > 0) {
		endA += overlap;
		endB += overlap;
	}
	tr.replace(gap.fromA + start, gap.fromA + endA, b.slice(gap.fromB + start, gap.fromB + endB));
}

/** The steps that turn the shown document into `next`. */
export function editTo(state: EditorState, next: ProseMirrorNode): Transaction {
	const { doc } = state;
	let tr = state.tr;
	// From the end, so the positions of the gaps before are still those of `doc`.
	for (const gap of gapsBetween(doc, next).reverse()) replaceGap(tr, doc, next, gap);
	// Fitting a slice can differ from `next` in an unusual structure: the whole body then.
	if (!tr.doc.content.eq(next.content))
		tr = state.tr.replaceWith(0, doc.content.size, next.content);
	for (const [name, value] of Object.entries(next.attrs))
		if (!sameAttr(doc.attrs[name], value)) tr.setDocAttribute(name, value);
	return tr;
}

/**
 * Shows `model` in the mounted view as one change (see `applyDocumentModel`). False when the
 * editor's guards refused it (Restrict Editing, a table whose structure is locked): nothing changed.
 */
export function applyModelEdit(core: EditorCore, model: DocumentModel): boolean {
	const view = core.view!;
	const before = view.state.doc;
	const tr = editTo(view.state, modelToDoc(model));
	if (!tr.docChanged) {
		if (model !== core.model) {
			core.model = model;
			core.markEditedOutsideBody();
		}
		return true;
	}
	// Out of the undo history: the host's values are its own, and Undo is held to content locks.
	// It fills locked controls, and the model is the result: no tracked revision of it, and no
	// formatting of the user's (a refusal would only replace the whole document instead).
	incomingModels.set(tr, model);
	view.dispatch(
		tr
			.setMeta('addToHistory', false)
			.setMeta(CONTROL_EDIT_META, true)
			.setMeta(trackChangesPluginKey, { tracked: true, replay: true }),
	);
	return view.state.doc !== before;
}
