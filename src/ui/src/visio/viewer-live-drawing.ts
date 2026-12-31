// Live changes of the open drawing: shows what others store as a change of it, and saves the
// user's own edits by themselves. Loads for a drawing whose storage offers it (viewer-live.ts); when
// to do what is decided by `createLiveDocument`, the same for every editor. What only this editor
// has loaded already is handed over in `LiveViewer`: an import would take it out of the first
// download into a file of its own.
import {
	createLazyMerger,
	saveToStorageResult,
	type DocumentStorage,
	type DocumentStoredVersion,
} from 'ooxml-core/embedding';
import { createLinkedMerger } from 'ooxml-core/visio/collab';
import { createLiveDocument, type LiveStatus } from '../files/live-document';
import { liveText } from '../files/live-text';
import type { ViewerState } from './controller';
import { receivedVersion } from './received-version';
import type { LiveDrawing, LiveTitle, LiveViewer } from './viewer-live';
import { watchActivity } from './viewer-live-activity';

/** Between two announcements that the drawing was updated. */
const ANNOUNCE_MS = 10_000;

const isSame = (a: Uint8Array | undefined, b: Uint8Array | undefined): boolean =>
	a === b || (!!a && !!b && a.length === b.length && a.every((value, i) => value === b[i]));

export function followDrawing(
	viewer: LiveViewer,
	storage: DocumentStorage,
	isEnabled: boolean,
): LiveDrawing {
	const { controller } = viewer;
	const linked = createLinkedMerger();
	const merge = createLazyMerger(async () => (await linked).merge);
	const activity = watchActivity(viewer.root);
	const parser = viewer.createParser();
	let isStopped = false;
	/** The viewer tells the state itself once it has this. */
	let isReady = false;
	/** A version is on its way into the drawing: that it changes then is no edit. */
	let isShowing = false;
	/** File > Save would make a copy of this drawing. */
	let needsCopy = false;
	let told: string | undefined;
	let announceTimer: ReturnType<typeof setTimeout> | undefined;
	let quietUntil = 0;

	const text = () => liveText(viewer.locale(), storage.label);

	/** At most once in a while, however many versions arrive. */
	function announce(): void {
		if (announceTimer !== undefined) return;
		const tell = () => {
			announceTimer = undefined;
			quietUntil = Date.now() + ANNOUNCE_MS;
			viewer.announce(text().t('updated'));
		};
		const wait = quietUntil - Date.now();
		if (wait > 0) announceTimer = setTimeout(tell, wait);
		else tell();
	}

	const isBusy = () => viewer.isBusy() || activity.isActive();

	/** Shows a version of the open file. An `AbortError` leaves the drawing as it was. */
	async function show(
		version: Pick<DocumentStoredVersion, 'bytes' | 'fileName'>,
		isUnsaved: boolean,
		mayShow: () => boolean,
	): Promise<void> {
		const { bytes, fileName } = version;
		const revision = viewer.revision();
		const open = controller.exportVsdx().bytes;
		// A version that cannot be compared is shown all the same, only without the undo steps.
		const { compare, join } = await linked;
		const changes = await compare(open, bytes).catch(() => undefined);
		const project = await projectChange(open, bytes, controller.state);
		isShowing = true;
		try {
			await controller.showVersion(
				receivedVersion({
					bytes,
					isUnsaved,
					changes,
					join,
					isNewHistory: !changes || project || !!changes.isSigned,
					parser,
					mayShow: () => !isStopped && revision === viewer.revision() && mayShow(),
				}),
			);
		} finally {
			isShowing = false;
		}
		viewer.shown({ bytes, fileName }, project);
	}

	/** File > Save without questions. True when it also showed what others stored. */
	async function save(): Promise<boolean> {
		const source = controller.sourceGeneration;
		const isOpen = () => !isStopped && source === controller.sourceGeneration;
		let revision = viewer.revision();
		const { bytes, keepOriginal } = await viewer.exportDrawing();
		const meta = await viewer.saveMeta(bytes, keepOriginal);
		if (keepOriginal || meta.reason === 'saveAs') {
			needsCopy = true;
			return false;
		}
		if (!isOpen()) return false;
		const result = await saveToStorageResult(storage, bytes, { ...meta, isAutomatic: true, merge });
		if (!isOpen() || result.keepOriginal) return false;
		const { stored } = result;
		let isNew = false;
		if (stored && revision === viewer.revision() && !isBusy()) {
			try {
				await show(stored, false, () => !isBusy());
				stored.shown();
				revision = viewer.revision();
				isNew = true;
				announce();
			} catch {
				// The edits are stored. What others wrote with them arrives as their next version.
			}
		}
		if (isOpen()) viewer.stored(result.fileName, revision);
		return isNew;
	}

	const live = createLiveDocument({
		live: storage.live!,
		merge,
		isDirty: () => viewer.isDirty(),
		isBusy,
		canSave: () => !needsCopy && viewer.canSave(),
		revision: () => viewer.revision(),
		snapshot: async () => (await viewer.exportDrawing()).bytes,
		async show(version) {
			await show(version, version.hasUnsaved, () => !isBusy());
			announce();
		},
		save,
		changed,
	});

	function changed(status: LiveStatus): void {
		if (isStopped || !isReady) return;
		const notice = text().notice(status);
		if (notice !== told) {
			told = notice;
			viewer.notice(notice);
		}
		viewer.changed(status);
	}

	const stopEvents = controller.onEvent((name, detail) => {
		if (name !== 'document-change') return;
		const { kind } = detail as { kind: string };
		if (kind !== 'save' && !(kind === 'remote' && isShowing)) live.edited();
	});

	function title(state: ViewerState): LiveTitle {
		const { t, state: describe } = text();
		const { status } = live;
		const isOn = status.state !== 'off';
		// What cannot be saved here must not read as saved.
		const isUnsaved = (status.state === 'live' || !isOn) && viewer.isDirty();
		const isReadOnly = !state.canEdit && (status.state === 'live' || !isOn);
		return {
			autosave: {
				enabled: isOn,
				label: t('autosave'),
				stateLabel: t(isOn ? 'on' : 'off'),
				toggleLabel: t('autosave'),
				title: t('hint'),
			},
			status: isReadOnly ? '' : isUnsaved ? t('pending') : isOn ? describe(status) : '',
			isWorking: status.state === 'saving' || status.state === 'receiving',
		};
	}

	if (!isEnabled) live.setEnabled(false);
	isReady = true;
	return {
		merge,
		title,
		get status() {
			return live.status;
		},
		setEnabled: (value) => live.setEnabled(value),
		edited: () => live.edited(),
		saved: () => live.saved(),
		// The user waits for this one with nothing else going on but the save itself.
		showStored: async (version) => {
			await show(version, false, () => true);
		},
		stop() {
			isStopped = true;
			live.stop();
			stopEvents();
			activity.stop();
			clearTimeout(announceTimer);
			parser.dispose?.();
			if (told !== undefined) viewer.notice(undefined);
		},
	};
}

/** Whether the macros of the two are other ones. Reading them never runs any. */
async function projectChange(
	open: Uint8Array,
	newer: Uint8Array,
	{ document }: ViewerState,
): Promise<boolean> {
	try {
		// A static import would cut the reader of packages out of the first download.
		const { readVisioVbaProject } = await import('ooxml-core/visio');
		const [before, after] = await Promise.all([
			document?.vba ? readVisioVbaProject(open) : undefined,
			readVisioVbaProject(newer),
		]);
		return !isSame(before, after);
	} catch {
		return true;
	}
}
