/**
 * `customization.forceTrackChanges`: Track Changes stays on, as under Word's tracked-changes
 * protection (`w:edit="trackedChanges"`), but without that protection's other rules: changes can
 * still be accepted and rejected (as `review` and `customization.revisions` allow). Turning it on
 * records formatting too, the way Word does when it enforces tracked changes.
 */
import type { DocumentModel } from 'ooxml-core/docx';
import { Plugin, type Transaction } from 'prosemirror-state';
import { DocAttrStep } from 'prosemirror-transform';
import type { EditorView } from 'prosemirror-view';
import { findLocalizedControl } from './localization';
import { REMOTE_TRANSACTION_META } from './track-changes-mode';

const RECORDING = ['trackChanges', 'trackFormatting'] as const;

/** `model` with Track Changes and formatting tracking on (the same object when they already are). */
export function withForcedTracking(model: DocumentModel): DocumentModel {
	return model.trackChanges && model.trackFormatting !== false
		? model
		: { ...model, trackChanges: true, trackFormatting: true };
}

/**
 * The model to save: with `restoreOnSave`, the tracking settings `opened` holds (the document's own,
 * as opened) instead of the forced ones; the recorded changes stay.
 */
export function savedTracking(
	model: DocumentModel,
	restore: boolean,
	opened: Pick<DocumentModel, 'trackChanges' | 'trackFormatting'>,
): DocumentModel {
	if (!restore) return model;
	const { trackChanges: _changes, trackFormatting: _formatting, ...rest } = model;
	return {
		...rest,
		...(opened.trackChanges !== undefined && { trackChanges: opened.trackChanges }),
		...(opened.trackFormatting !== undefined && { trackFormatting: opened.trackFormatting }),
	};
}

/** Whether `tr` turns Track Changes or formatting tracking off. */
const stopsRecording = (tr: { steps: readonly unknown[] }): boolean =>
	tr.steps.some((step) => {
		if (!(step instanceof DocAttrStep)) return false;
		const { attr, value } = step as unknown as { attr: string; value: unknown };
		return (RECORDING as readonly string[]).includes(attr) && !value;
	});

/** A change that came from a collaboration room: the body binding or the room's settings map. */
const isRemote = (tr: Transaction): boolean =>
	tr.getMeta('y-sync$') !== undefined || Boolean(tr.getMeta(REMOTE_TRANSACTION_META));

/**
 * Refuses local transactions that turn Track Changes or formatting tracking off while it is
 * forced, whatever runs them (the ribbon, Tracking Options, undo, a host script). A room's
 * settings changed by another peer still reach this editor, so it stays in step with the room;
 * it keeps recording anyway (`EditorCore.recordsChanges` and the formatting predicate of
 * `trackChangesPlugin`).
 */
export function forcedTrackingPlugin(isForced: () => boolean): Plugin {
	return new Plugin({
		filterTransaction: (tr) => !isForced() || isRemote(tr) || !stopsRecording(tr),
	});
}

/** Turns recording on in an open document when the customisation starts forcing it. */
export function enforceTracking(view: EditorView): void {
	const { state } = view;
	const tr = state.tr;
	if (!state.doc.attrs.trackChanges) tr.setDocAttribute('trackChanges', true);
	if (state.doc.attrs.trackFormatting === false) tr.setDocAttribute('trackFormatting', true);
	if (tr.docChanged) view.dispatch(tr.setMeta('addToHistory', false));
}

/** While forced, Review > Track Changes shows pressed and disabled, Tracking Options disabled. */
export function syncForcedTrackingControls(toolbar: HTMLElement, forced: boolean): void {
	if (!forced) return;
	const track = findLocalizedControl<HTMLButtonElement>(toolbar, 'Track changes');
	if (track) {
		track.setAttribute('aria-pressed', 'true');
		track.disabled = true;
	}
	const options = findLocalizedControl<HTMLButtonElement>(toolbar, 'Tracking options');
	if (options) options.disabled = true;
}
