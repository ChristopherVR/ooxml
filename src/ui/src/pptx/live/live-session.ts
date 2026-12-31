/**
 * Live changes of the open presentation: what others store is shown as changes of the open deck,
 * and the user's own edits are saved by themselves. Loaded by `live-document-controller` for a
 * storage that has `live`; `files/live-document` decides when, this does it.
 */
import type {
	DocumentLiveSource,
	DocumentStorage,
	DocumentStoredVersion,
} from 'ooxml-core/embedding';
import type { PptxData, PptxHandler, PptxHandlerLoadOptions } from 'ooxml-core/pptx';
import { VersionNotComparableError, type ReadDeck } from 'ooxml-core/pptx/editor/live';

import { createLiveDocument, type LiveStatus } from '../../files/live-document';
import { liveText, type LiveText } from '../../files/live-text';
import { deliverAutomaticSave, mergePowerPointFiles } from '../export/presentation-save';
import type { CompatibilityWarningToast } from '../render/compatibility-warning-toasts';
import type { DeckReplacement } from '../render/deck-replacement';
import { createShowGate, shownSlideChange } from '../render/show-gate';
import type { LiveSlideShow } from '../render/show-updates';
import type {
	LiveDeckFields,
	LiveDeckStep,
	OpenDeckFields,
	RewrittenStep,
	VersionFields,
} from './deck-fields';
import { isPresentationMacroRunning } from '../render/vba-save';
import { readDeckUpdate } from './deck-update';
import { followEditor } from './editor-busy';
import { createLiveNotice } from './live-notice';

/** What the editor puts in place of the open deck, all in one task. */
export interface LiveDeckUpdate extends VersionFields {
	/** Every value the editor keeps; those that did not change are the same objects. */
	readonly fields: LiveDeckFields;
	/** It goes on with the deck. The one before is let go by the caller. */
	readonly handler: PptxHandler;
	readonly data: PptxData;
	/** The playable media by part: add these to those the deck has. */
	readonly mediaUrls: ReadonlyMap<string, string>;
	/** The `blob:` URLs among them that end with the deck. */
	readonly blobUrls: readonly string[];
}

/** The open presentation, as a binding has it. All of it is read when it is asked for. */
export interface LiveDeckHost {
	root(): HTMLElement | null;
	handler(): PptxHandler | null | undefined;
	fields(): OpenDeckFields;
	/** What else is an edit when it is replaced (see `savedPresentationRevision`). */
	sources(): readonly unknown[];
	mediaUrls(): ReadonlyMap<string, string>;
	/** Maps every undo and redo step; neither a step nor an edit. */
	rewriteHistory(map: (step: LiveDeckStep) => RewrittenStep): void;
	/**
	 * Shows the update as a change made by others: no undo step, no edit, and the selection, the
	 * scroll position and the zoom stay. Everything is on screen, and `fields()` gives it, when this
	 * returns. The undo steps are brought along with `update.step`.
	 */
	install(update: LiveDeckUpdate): void;
	isDirty(): boolean;
	/** The presentation has unsaved changes, although nobody edited it here. */
	markDirty(): void;
	/** The presentation is stored as it is, as after a save. */
	saved(): void;
	/** A drag or a preview of a gallery, or a slide show that {@link slideShow} does not tell of. */
	isBusy(): boolean;
	/**
	 * The slide show that runs now. A viewer that has this takes versions during a show, as
	 * `render/show-updates` decides, and must leave the show out of {@link isBusy}. The controller has
	 * it from its `startShow`.
	 */
	slideShow?(): LiveSlideShow | undefined;
	/** The presentation as File > Save writes it, with its unsaved state left alone. */
	serialize(): Promise<Uint8Array>;
	load(): Pick<PptxHandlerLoadOptions, 'allowExternalImages' | 'limits'>;
	translate(key: string): string;
	notify?: ((toast: CompatibilityWarningToast) => void) | undefined;
}

export interface LiveSessionOptions {
	host: LiveDeckHost;
	storage: DocumentStorage & { readonly live: DocumentLiveSource };
	/** The name of the open file. */
	fileName: () => string | undefined;
	/** Whether the user may edit the presentation and it is a file that a save goes to. */
	canSave: () => boolean;
	/** The one that shows a version when it cannot be shown as changes. */
	replacement: Pick<DeckReplacement, 'showStored' | 'noticeAfter'>;
	/** The version is named so: the open file is still the same one. */
	adopt: (version: DocumentStoredVersion) => Promise<void>;
	revision: () => unknown;
	changed: (status: LiveStatus) => void;
}

export { prepareAudienceDeck } from './deck-update';

export interface LiveSession {
	readonly text: LiveText;
	readonly status: LiveStatus;
	/** A version waits during a slide show, and {@link updateShow} can show it. */
	readonly canUpdateShow: boolean;
	/** Shows the version that waits, as soon as nothing moves on screen. */
	updateShow(): void;
	edited(): void;
	saved(): void;
	setEnabled(isEnabled: boolean): void;
	/** Shows what a save the user asked for stored together with the changes of others. */
	show(version: DocumentStoredVersion): Promise<void>;
	stop(): void;
}

const edited = (): Error => new Error('The presentation was edited while a new version was read');

export function startLiveSession(options: LiveSessionOptions): LiveSession {
	const { host, storage, revision } = options;
	const text = liveText(host.translate('pptx.common.languageTag'), storage.label);
	const activity = followEditor(host.root);
	const notice = createLiveNotice({
		after: options.replacement.noticeAfter,
		root: host.root,
		text,
		closeLabel: () => host.translate('pptx.common.close'),
	});
	/** File > Save would write a copy, or ask. */
	let isCopyOnly = false;
	let isStopped = false;
	/** The version on screen, or the open deck as it was written, for as long as nobody edits it. */
	let known: { revision: unknown; deck: Uint8Array | ReadDeck } | undefined;

	const gate = createShowGate(() => host.slideShow?.());
	const isBusy = () =>
		activity.isBusy() ||
		host.isBusy() ||
		gate.isMoving() ||
		isPresentationMacroRunning(host.handler());

	async function snapshot(): Promise<Uint8Array> {
		const at = revision();
		const bytes = await host.serialize();
		if (revision() === at) known = { revision: at, deck: bytes };
		return bytes;
	}

	/** Applies what differs. `isCurrent` is asked right before. */
	async function apply(
		version: DocumentStoredVersion,
		isCurrent: () => boolean,
		isAsked: boolean,
	): Promise<void> {
		const handler = host.handler();
		if (!handler) throw edited();
		const at = revision();
		const before = known && known.revision === at ? known.deck : await snapshot();
		if (revision() !== at) throw edited();
		const update = await readDeckUpdate(host, handler, before, version.bytes);
		try {
			const admit = () =>
				gate.admit((slideId) => shownSlideChange(slideId, update.open, update.fields), isAsked);
			admit();
			await options.adopt(version);
			if (isStopped || revision() !== at || host.handler() !== handler || !isCurrent())
				throw edited();
			// The presenter may have moved on.
			admit();
			update.install();
		} catch (error) {
			update.discard();
			throw error;
		}
		known = { revision: revision(), deck: update.next };
	}

	/** Shows the version, as changes where that is possible. */
	async function show(
		version: DocumentStoredVersion,
		hasUnsaved: boolean,
		isCurrent: () => boolean,
		isAsked = false,
	): Promise<void> {
		const at = revision();
		try {
			await apply(version, isCurrent, isAsked);
		} catch (error) {
			if (!(error instanceof VersionNotComparableError)) throw error;
			if (isStopped || revision() !== at || !isCurrent()) throw edited();
			// Opening it again would end the show.
			gate.admitReopening();
			known = undefined;
			await options.replacement.showStored(version);
		}
		gate.shown();
		if (hasUnsaved) host.markDirty();
		else host.saved();
		// Neither is an edit.
		if (known) known = { ...known, revision: revision() };
		notice.shown();
	}

	/** True when it also showed what others stored. */
	async function save(): Promise<boolean> {
		const at = revision();
		const name = options.fileName();
		const bytes = await snapshot();
		const result = await deliverAutomaticSave({ storage, bytes, fileName: name });
		if (!result) {
			isCopyOnly = true;
			return false;
		}
		if (host.notify) result.warnings().forEach(host.notify);
		if (revision() !== at || isStopped) return false;
		const { stored } = result;
		if (!stored) {
			host.saved();
			return false;
		}
		try {
			await show(stored, false, () => !isBusy());
			stored.shown();
			return true;
		} catch {
			// Edited meanwhile, say. The storage still knows what is shown, and offers it again.
			return false;
		}
	}

	const document = createLiveDocument({
		live: storage.live,
		merge: mergePowerPointFiles,
		isDirty: () => host.isDirty(),
		isBusy,
		isHeld: gate.isHeld,
		canSave: () => !isCopyOnly && options.canSave(),
		revision,
		snapshot,
		show: (version, isAsked) =>
			show(version, version.hasUnsaved, () => !isBusy(), isAsked).finally(() => {
				if (gate.isBlocked()) options.changed(document.status);
			}),
		save,
		changed(status) {
			notice.update(status);
			options.changed(status);
		},
	});
	return {
		text,
		get status() {
			return document.status;
		},
		get canUpdateShow() {
			return document.status.waiting && !gate.isBlocked();
		},
		updateShow: document.updateNow,
		edited: document.edited,
		saved: document.saved,
		setEnabled: document.setEnabled,
		show: (version) => show(version, false, () => true),
		stop() {
			isStopped = true;
			document.stop();
			activity.stop();
			notice.remove();
		},
	};
}
