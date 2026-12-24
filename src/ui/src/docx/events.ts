import type { DocumentModel } from 'ooxml-core/docx';
import type { RibbonAddInCommandDetail } from 'ooxml-core/ribbon';
import type { DocxSelectionRange, FieldSelection, StepBatch } from 'ooxml-core/docx/ui';
import type { LiveStatus } from '../files/live-document';
import type { DocxCollaborationState } from './collaboration-types';
import type { FileCommandDetail } from './file-commands';
import type { PageChangeDetail } from './page-sync';
import type { PresenceMessage } from './presence';
import type { RibbonAction } from './ribbon';
import type { DocumentView } from './document-views';

/** The detail of `readonly-change`. */
export interface ReadOnlyChangeDetail {
	readOnly: boolean;
	locked: boolean;
	hostReadOnly: boolean;
}

/** Whether the reader can edit (`edit`) or only read (`view`, the effective read-only state). */
export type DocxEditorMode = 'edit' | 'view';

/** The detail of `mode-change`: the editing mode and the document view (layout) shown. */
export interface DocxModeChangeDetail {
	mode: DocxEditorMode;
	view: DocumentView;
}

/**
 * The detail of `document-load`: the document now shown, its file name and where it came from
 * (`file` for `load()`, File > Open and a restored recovery copy, `cloud` for a cloud place,
 * `model` for an assigned `documentModel` or File > New).
 */
export interface DocxDocumentLoadDetail {
	model: DocumentModel;
	fileName: string;
	source: 'file' | 'cloud' | 'model';
}

/** Every CustomEvent the `<docx-editor>` element (and its controllers) dispatches, with its detail. */
export interface DocxEditorEventMap {
	/** The document changed through editing, review actions or edits outside the main surface. */
	'document-change': CustomEvent<DocumentModel>;
	/** Loading, saving, printing or an edit failed. */
	'document-error': CustomEvent<Error>;
	/**
	 * A non-fatal notice, for example that a print layout could not be produced faithfully. Those of a
	 * shared document are cancelable: the editor shows them in a bar unless the host calls
	 * `preventDefault()` to show them itself. Their texts are the `*_MESSAGE` constants of
	 * `ooxml-core/collab` in the editor's language (`translateCollabText`): content of a co-author was
	 * left out, a list could not be shared, or the room's document replaced changes made before joining.
	 */
	'document-warning': CustomEvent<string>;
	/**
	 * Read-only changed: the user toggled it from the editor chrome, the host's switch changed or a
	 * collaboration role did. `readOnly` is the effective value, `locked` says a `viewer` role holds
	 * it, and `hostReadOnly` is the host's own switch. A controlled parent mirrors only
	 * `hostReadOnly`, so a role lock is never written into the host's setting.
	 */
	'readonly-change': CustomEvent<ReadOnlyChangeDetail>;
	/** A ribbon control was activated. Bubbles from inside the shadow tree. */
	'ribbon-action': CustomEvent<RibbonAction>;
	/** The user changed which ribbon commands are shown (File > Customize Ribbon); persist the ids if you want them kept. */
	'ribbon-customize': CustomEvent<readonly string[]>;
	/** Cancelable: call `preventDefault()` to handle a File command (open/save/…) yourself. */
	'file-command': CustomEvent<FileCommandDetail>;
	/** Print Layout's current page or page count changed (approximate pagination, not Word's). */
	'page-change': CustomEvent<PageChangeDetail>;
	/** Unsaved-changes state flipped: true after an edit, false after save, load or `markClean()`. */
	'dirty-change': CustomEvent<boolean>;
	/** Local presence changed; transport it to other clients. */
	'presence-send': CustomEvent<PresenceMessage>;
	/** Local steps are pending; transport the batch to the collaboration authority. */
	'collaboration-send': CustomEvent<StepBatch>;
	/** Sharing started, stopped, reconnected, synced or the people in the room changed. */
	'collaboration-change': CustomEvent<DocxCollaborationState>;
	/** A command of a host tab (`ribbonAddIns`) was chosen. */
	'office-ribbon-add-in': CustomEvent<RibbonAddInCommandDetail>;
	/**
	 * The selection came onto another body field: a click or a caret in it, or a selection within
	 * it (the whole field when `atomicFields` is on). Names the field as the model holds it.
	 */
	'field-select': CustomEvent<FieldSelection>;
	'selection-change': CustomEvent<DocxSelectionRange | null>;
	/** A document is shown and ready: loaded from bytes or a cloud place, or assigned as a model. */
	'document-load': CustomEvent<DocxDocumentLoadDetail>;
	/** Live changes of the open file (`DocumentStorage.live`) started, or their state changed. */
	'live-status': CustomEvent<LiveStatus>;
	/** The zoom changed, in percent (the slider, the ribbon, a pinch, the automatic fit or `setZoom`). */
	'zoom-change': CustomEvent<number>;
	/** The editing mode (`edit` or `view`) or the document view (Print Layout, Draft...) changed. */
	'mode-change': CustomEvent<DocxModeChangeDetail>;
}

export type DocxEditorEventName = keyof DocxEditorEventMap;
/** Detail payload type of the named event. */
export type DocxEditorEventDetail<K extends DocxEditorEventName> =
	DocxEditorEventMap[K] extends CustomEvent<infer D> ? D : never;

/** Runtime list of every event name; the `satisfies` check keeps it a subset of the map. */
export const DOCX_EDITOR_EVENTS = [
	'document-change',
	'document-error',
	'document-warning',
	'readonly-change',
	'ribbon-action',
	'ribbon-customize',
	'file-command',
	'page-change',
	'dirty-change',
	'presence-send',
	'collaboration-send',
	'collaboration-change',
	'office-ribbon-add-in',
	'field-select',
	'selection-change',
	'document-load',
	'live-status',
	'zoom-change',
	'mode-change',
] as const satisfies readonly DocxEditorEventName[];

/** Typed listener for plain elements (such as the ribbon) that are not a `<docx-editor>`. */
export function on<K extends DocxEditorEventName>(
	target: EventTarget,
	name: K,
	listener: (event: DocxEditorEventMap[K]) => void,
): void {
	target.addEventListener(name, (event) => listener(event as DocxEditorEventMap[K]));
}

/**
 * Dispatches a typed, bubbling, composed CustomEvent. Returns false when a cancelable event was
 * canceled by a listener (same contract as `EventTarget.dispatchEvent`).
 */
export function emit<K extends DocxEditorEventName>(
	target: EventTarget,
	name: K,
	detail: DocxEditorEventDetail<K>,
	options: { cancelable?: boolean } = {},
): boolean {
	return target.dispatchEvent(
		new CustomEvent(name, {
			detail,
			bubbles: true,
			composed: true,
			...options,
		}),
	);
}
