/**
 * Live changes of a stored presentation, shared by all five bindings.
 *
 * When the storage of the open presentation has `live` (`ooxml-core/embedding`), the viewer shows
 * what others store while it is open and saves the user's own edits by itself. This controller
 * decides when that runs; the work is in `live/live-session`, which loads only then. A binding
 * creates one controller, passes it to its `createDeckReplacement`, calls
 * {@link LiveDocumentController.sync} whenever anything of the presentation changed, and maps
 * {@link titleBarLiveView} onto its title bar.
 *
 * The AutoSave switch of the title bar is one preference of the viewer. It governs the recovery
 * copies as before, and with live changes those too: off stops receiving as well as saving. A host
 * that passes `autosave: false` keeps its own recovery copies; live changes still run, and the
 * switch is then theirs alone.
 *
 * @module render/controller/live-document-controller
 */
import type { DocumentStorage, DocumentStoredVersion } from 'ooxml-core/embedding';

import type { LiveStatus } from '../../../files/live-document';
import type { LiveText } from '../../../files/live-text';
import type {
	LiveDeckHost,
	LiveDeckUpdate,
	LiveSession,
	LiveSessionOptions,
} from '../../live/live-session';
import {
	autosaveSnapshotMark,
	autosaveSourcesChanged,
	type AutosaveSnapshotMark,
} from '../autosave-tick';
import type { CloudDocumentController } from '../cloud-open';
import type { DeckReplacement } from '../deck-replacement';
import { parsePresentationSessionId } from '../presentation-session';
import { presentationVbaRevision } from '../vba-save';
import type { PptxController } from './controller';
import { createControllerStore } from './controller';
import {
	createLiveShow,
	type LiveShowDeps,
	type LiveShowSource,
	type RunningShow,
} from './live-show';
import type { PresenterSessionControllerDeps } from './presenter-session-controller';
import {
	loadPresenterSessionDeck,
	type PptxPresenterSessionOptions,
} from './presenter-session-host';

export type { LiveState, LiveStatus } from '../../../files/live-document';
export type {
	LiveDeckFields,
	LiveDeckStep,
	OpenDeckFields,
	RewrittenStep,
} from '../../live/deck-fields';
export type { LiveDeckHost, LiveDeckUpdate } from '../../live/live-session';
export type { LiveSlideShow } from '../show-updates';
export type { LiveShowSource, LiveShowView, RunningShow, ShowDeckChange } from './live-show';

/** What the viewer around the presentation says about it now. */
export interface LiveDocumentView {
	/** The storage of the open file, not one that reports save progress. */
	storage: DocumentStorage | undefined;
	fileName: string | undefined;
	/** Started with File > New, and not saved yet. */
	isNew: boolean;
	/** The whole presentation is there: nothing loads, nothing failed. */
	isLoaded: boolean;
	/** A room owns the slides. */
	isShared: boolean;
	/** A password protects the file, so what is stored cannot be read. */
	isProtected: boolean;
	canEdit: boolean;
	/** The AutoSave switch. */
	isEnabled: boolean;
}

export interface LiveDocumentHost extends LiveDeckHost {
	view(): LiveDocumentView;
	documents: Pick<CloudDocumentController, 'isPicked' | 'savedAs' | 'track'>;
	/** The settings of the viewer, for Keep Slides Updated. */
	options?: LiveShowDeps['options'];
	/** The host's `onLiveStatus`. */
	onStatus(status: LiveStatus): void;
}

export interface LiveDocumentState {
	/** Undefined while the open presentation has no live changes. */
	readonly status?: LiveStatus;
	readonly text?: LiveText;
	/**
	 * A slide show runs, others stored a newer version, and it waits: the presenter can ask for it
	 * with {@link LiveDocumentController.updateShow}. False for a version that only the end of the
	 * show can bring, because it cannot be shown as changes.
	 */
	readonly canUpdateShow?: boolean;
}

export interface LiveDocumentController extends PptxController<LiveDocumentState> {
	/**
	 * Call after anything of the presentation changed. It reads all of `host` in the same task, so
	 * a reactive scope that calls it runs again for whatever it depends on.
	 */
	sync(): void;
	/** Whether the open presentation has live changes, running or not yet. */
	isLive(): boolean;
	/** The one that takes over when a version cannot be shown as changes. */
	attach(replacement: Pick<DeckReplacement, 'showStored' | 'noticeAfter'>): void;
	/**
	 * Another presentation is about to take the place of the open one. Its file may apply before its
	 * slides are there, and what is still open must never be stored in it.
	 */
	loading(): void;
	/** The whole presentation is there. */
	loaded(): void;
	/**
	 * Calls `listener` when another presentation takes the place of the open one, until the returned
	 * function is called. Slides of different files have the same ids: whatever goes on with the open
	 * slides must end then.
	 */
	onReplaced(listener: () => void): () => void;
	/** A save the user asked for succeeded: `storage` holds the open presentation. */
	saved(storage: DocumentStorage): void;
	/** Shows the version as changes; `false` when it has to be opened instead. */
	show(version: DocumentStoredVersion): Promise<boolean>;
	/** Update Slides during a slide show: see {@link LiveDocumentState.canUpdateShow}. */
	updateShow(): void;
	/** What the controls of Keep Slides Updated read and change. */
	readonly keepUpdated: LiveShowSource;
	/**
	 * A slide show starts, and versions may arrive while it runs. The function it returns ends it.
	 * Without this the viewer has to be busy (`isBusy`) for as long as it presents.
	 */
	startShow(show: RunningShow): () => void;
	/** The slide show that runs now. */
	runningShow(): RunningShow | undefined;
	/**
	 * The presentation for a presenter session, of the presenter and of the audience window: the
	 * audience gets what the presenter has open, and every later version of it. `options` is the
	 * `presenterSession` of the host.
	 */
	sessionDecks(
		options: () => PptxPresenterSessionOptions | null | undefined,
	): Required<Pick<PresenterSessionControllerDeps, 'getCurrentDeck' | 'prepareAudienceDeck'>>;
	/** Stops what runs, until the next {@link sync}. */
	stop(): void;
	/** The viewer is gone. */
	dispose(): void;
}

/** How long the deck for an audience window waits when a change came into its write. */
const DECK_RETRY_MS = 250;

export function createLiveDocumentController(host: LiveDocumentHost): LiveDocumentController {
	const store = createControllerStore<LiveDocumentState>({});
	let replacement: Pick<DeckReplacement, 'showStored' | 'noticeAfter'> | undefined;
	let revision = 0;
	let mark: AutosaveSnapshotMark | undefined;
	let isDisposed = false;
	let isLoading = false;
	/**
	 * The changes of the file that holds the open presentation, once known. A host may set the next
	 * file before its content: what is still open then must not be stored in that.
	 */
	let home: object | undefined;
	/** What the session runs for, or is loading for. */
	let current:
		| {
				live: object;
				fileName: string | undefined;
				/** The name others gave the file, until the viewer has it too. */
				renamed?: string;
				isEnabled: boolean;
				session?: LiveSession;
		  }
		| undefined;

	/** A number for the deck as it is now: every edit replaces one of these values. */
	const getRevision = (): number => {
		const handler = host.handler();
		const vba = presentationVbaRevision(handler);
		const sources = [
			handler,
			// Once the macros of a package are known, it stands for them until they are edited.
			vba === handler ? undefined : vba,
			...Object.values(host.fields()),
			...host.sources(),
		];
		if (!mark || autosaveSourcesChanged(mark, sources)) {
			revision += 1;
			mark = autosaveSnapshotMark('', sources);
		}
		return revision;
	};

	/**
	 * Whether the storage holds the open presentation at all. A new one, one picked from this device
	 * and a recovery copy are not what it holds, and must never be stored over that by themselves:
	 * only the user's own save makes them its file.
	 */
	const isStored = ({ isNew }: LiveDocumentView): boolean =>
		!isNew && !host.documents.isPicked() && !host.handler()?.isRecoveryCopy?.();

	const isHome = (live: object): boolean => home === undefined || home === live;

	const stop = (): void => {
		if (!current) return;
		current.session?.stop();
		current = undefined;
		store.set({});
	};

	const start = (view: LiveDocumentView, storage: LiveSessionOptions['storage']): void => {
		const own: NonNullable<typeof current> = {
			live: storage.live,
			fileName: view.fileName,
			isEnabled: true,
		};
		current = own;
		import('../../live/live-session').then(
			({ startLiveSession }) => {
				if (current !== own || !replacement) return;
				const session = startLiveSession({
					host: deck,
					storage,
					replacement,
					fileName: () => host.view().fileName,
					canSave: () => {
						const { canEdit, isNew } = host.view();
						return canEdit && !isNew && host.fields().signatures === undefined;
					},
					adopt: async (version) => {
						// The host may hand these bytes back as its content: they are this presentation.
						await host.documents.track(async () => version.bytes);
						if (current !== own) return;
						// Renamed by others: still the same file, so nothing starts over.
						own.renamed = version.fileName;
						host.documents.savedAs(version.fileName);
					},
					revision: getRevision,
					changed: (status) => {
						if (current !== own) return;
						const isNew = store.getSnapshot().status !== status;
						const canUpdateShow = own.session?.canUpdateShow ?? false;
						store.update((state) => ({ ...state, status, canUpdateShow }));
						if (isNew) host.onStatus(status);
					},
				});
				own.session = session;
				store.set({ status: session.status, text: session.text });
				host.onStatus(session.status);
				controller.sync();
			},
			// Without the module the presentation is saved as with any other storage.
			() => undefined,
		);
	};

	const show = createLiveShow({
		root: () => host.root(),
		options: () => host.options?.(),
		translate: (key) => host.translate(key),
		state: () => ({ ...store.getSnapshot(), isShared: host.view().isShared }),
		updateShow: () => current?.session?.updateShow(),
	});
	/** The viewer, with its slide show. The host may be a proxy, so it is no copy. */
	const deck: LiveDeckHost = Object.create(host, {
		slideShow: { value: () => show.running() ?? host.slideShow?.() },
		install: {
			value(update: LiveDeckUpdate) {
				const before = host.fields().slides;
				const now = update.fields.slides;
				const slideAt = show.changing({
					before,
					now,
					slideAt: (index) => update.slideAt(before, index, now),
				});
				host.install({ ...update, slideAt: (_slides, index) => slideAt(index) });
			},
		},
	});
	store.subscribe(show.changed);
	/** The audience window follows its presenter, not the file. */
	const isAudience = (): boolean =>
		typeof location !== 'undefined' && parsePresentationSessionId(location.hash) !== null;

	/** Not in this task: a viewer may tell from a reactive scope, which must not depend on the deck. */
	const syncSoon = (): void => void Promise.resolve().then(() => controller.sync());

	const replaced = new Set<() => void>();
	let seen = 0;
	let wasDirty = false;
	const controller: LiveDocumentController = {
		getSnapshot: store.getSnapshot,
		subscribe: store.subscribe,
		sync() {
			if (isDisposed) return;
			show.changed();
			const view = host.view();
			const live = view.storage?.live;
			if (!live || isAudience()) return stop();
			// Read before anything ends this: a reactive scope must also run again for the first edit.
			const at = getRevision();
			const isDirty = host.isDirty();
			// In a room, a load may only bring the package of the slides that are open.
			if (view.isShared) isLoading = false;
			if (isLoading || !view.isLoaded) return stop();
			home ??= live;
			const canRun = isHome(live) && isStored(view) && !view.isShared && !view.isProtected;
			if (!canRun) return stop();
			if (current?.renamed !== undefined && current.renamed === view.fileName)
				current.fileName = view.fileName;
			if (current && (current.live !== live || current.fileName !== view.fileName)) stop();
			if (!current) {
				seen = at;
				wasDirty = isDirty;
				return start(view, view.storage as LiveSessionOptions['storage']);
			}
			const { session } = current;
			if (!session) return;
			if (view.isEnabled !== current.isEnabled) {
				current.isEnabled = view.isEnabled;
				session.setEnabled(view.isEnabled);
			}
			// A viewer may tell of the edit first and of the unsaved state after it.
			const isEdit = isDirty && (at !== seen || !wasDirty);
			seen = at;
			wasDirty = isDirty;
			if (isEdit) session.edited();
		},
		isLive() {
			const view = host.view();
			const live = view.storage?.live;
			return !!live && !isAudience() && isHome(live) && isStored(view);
		},
		attach(next) {
			replacement = next;
		},
		loading() {
			isLoading = true;
			stop();
			// Not in this task, as above. In a room, the slides stay those of the room.
			if (replaced.size)
				void Promise.resolve().then(() => {
					if (!host.view().isShared) for (const listener of [...replaced]) listener();
				});
		},
		loaded() {
			isLoading = false;
			home = undefined;
			syncSoon();
		},
		onReplaced(listener) {
			replaced.add(listener);
			return () => void replaced.delete(listener);
		},
		saved({ live }) {
			// Of a storage that was replaced meanwhile this says nothing new.
			if (!live || live !== host.view().storage?.live) return;
			// It may be the file of the storage only from now on.
			home = live;
			if (current?.live === live) current.session?.saved();
			else syncSoon();
		},
		async show(version) {
			const session = current?.session;
			// Switched off, a save shows what it combined as with any other storage.
			if (!session || !current?.isEnabled) return false;
			await session.show(version);
			return true;
		},
		updateShow: show.updateShow,
		keepUpdated: show,
		startShow: show.start,
		runningShow: show.current,
		sessionDecks: (options) => ({
			async getCurrentDeck() {
				const write = async (delayMs: number) => {
					await new Promise((resolve) => setTimeout(resolve, delayMs));
					const { isLoaded, isProtected } = host.view();
					// Written with its password, the audience window would ask the room for it.
					return isLoaded && !isProtected ? host.serialize() : null;
				};
				// A deck that was just installed is not in all of the viewer yet, and one that is
				// installed during the write ends it.
				return write(0).catch(() => write(DECK_RETRY_MS));
			},
			async prepareAudienceDeck(sessionId) {
				const [bytes, { prepareAudienceDeck }] = await Promise.all([
					loadPresenterSessionDeck(options(), sessionId),
					import('../../live/live-session'),
				]);
				if (!bytes) throw new Error('The presentation of the slide show is gone');
				return prepareAudienceDeck(deck, new Uint8Array(bytes));
			},
		}),
		stop() {
			stop();
			show.stop();
		},
		dispose() {
			isDisposed = true;
			controller.stop();
		},
	};
	return controller;
}

/** The part of a title bar that live changes take over. */
export interface TitleBarLiveView {
	readonly isEnabled: boolean;
	/** The texts, in the language of the viewer. */
	readonly label: string;
	readonly stateLabel: string;
	readonly hint: string;
	/** In the place that otherwise says whether the presentation is saved. */
	readonly status: string;
	readonly tone: 'idle' | 'saving' | 'error';
}

/** What the title bar shows for {@link LiveDocumentState}; undefined without live changes. */
export function titleBarLiveView(
	{ status, text }: LiveDocumentState,
	isDirty: boolean,
): TitleBarLiveView | undefined {
	if (!status || !text) return undefined;
	const { state } = status;
	const isEnabled = state !== 'off';
	return {
		isEnabled,
		label: text.t('autosave'),
		stateLabel: text.t(isEnabled ? 'on' : 'off'),
		hint: text.t('hint'),
		// Edits that are not saved by themselves, as in a signed file, are not "saved".
		status: state === 'live' && isDirty ? text.t('pending') : text.state(status),
		tone:
			state === 'saving' || state === 'receiving'
				? 'saving'
				: state === 'conflict' || state === 'offline'
					? 'error'
					: 'idle',
	};
}
