// Live changes of the open workbook: connects the shared `createLiveDocument` with this editor.
import type { DocumentStorage, DocumentStoredVersion } from 'ooxml-core/embedding';
import { createLiveDocument, type LiveStatus } from '../files/live-document';
import { liveText, type LiveText } from '../files/live-text';
import type { EditorCore } from './editor-core';
import { mergeExcelFiles } from './editor-files';
import { emit } from './events';
import { watchUse } from './live-busy';
import type { LiveSession, LiveView } from './live-changes';
import { createLiveNotices } from './live-notices';
import { canSaveByItself, saveByItself, workbookSnapshot } from './live-save';
import { showVersion } from './live-show';

export function startLiveSession(
	core: EditorCore,
	/** A host may make a new one for the same file. */
	current: () => DocumentStorage,
	isEnabledFirst: boolean,
): LiveSession {
	const storage = current();
	let isEnabled = isEnabledFirst;
	let isStopped = false;
	let status: LiveStatus | undefined;
	let words: LiveText | undefined;
	let saving: Promise<void> | undefined;
	const text = (): LiveText => {
		if (words?.lang !== core.locale) words = liveText(core.locale, storage.label);
		return words;
	};
	const use = watchUse(core);
	const notices = createLiveNotices(core.ctx.root, core.vbaNotices, () => core.ctx.t('Close'));

	/** What an edit, a load or the end of a lock changes. */
	const state = () => `${core.fileGeneration}/${core.revision}/${core.readOnly}`;
	let seen = state();
	let wasDirty = core.dirty.dirty;

	const report = (next: LiveStatus) => {
		if (isStopped || next === status) return;
		const received = status?.received ?? 0;
		status = next;
		notices.update(next, text());
		if (next.received > received) notices.announce(text());
		emit(core.host, 'live-status', next);
		core.requestRender();
	};
	const showStored = async (version: DocumentStoredVersion) => {
		const isNew = await showVersion(core, version, {
			hasUnsaved: false,
			isCombined: true,
			isSaved: true,
			isStopped: () => isStopped,
		});
		seen = state();
		return isNew;
	};

	const document = createLiveDocument({
		live: storage.live!,
		merge: mergeExcelFiles,
		isDirty: () => core.dirty.dirty,
		isBusy: use.isBusy,
		canSave: () => canSaveByItself(core),
		revision: state,
		snapshot: () => workbookSnapshot(core),
		async show(version) {
			const { hasUnsaved } = version;
			const isNew = await showVersion(core, version, {
				hasUnsaved,
				isCombined: hasUnsaved,
				isStopped: () => isStopped,
			});
			seen = state();
			return isNew;
		},
		save() {
			const save = saveByItself(core, current(), showStored);
			const end = () => {
				saving = undefined;
			};
			saving = save.then(end, end);
			return save;
		},
		changed: report,
	});
	if (!isEnabled) document.setEnabled(false);
	report(document.status);

	return {
		get view(): LiveView {
			// Not `t`: these words are in the table of live changes, not in the one of the editor.
			const { t: liveWord, state: describe } = text();
			const now = document.status;
			return {
				autosave: {
					enabled: isEnabled,
					label: liveWord('autosave'),
					stateLabel: liveWord(isEnabled ? 'on' : 'off'),
					toggleLabel: liveWord('autosave'),
					title: liveWord('hint'),
				},
				...(isEnabled ? { status: describe(now) } : {}),
				tone:
					now.state === 'conflict'
						? 'error'
						: now.state === 'saving' || now.state === 'receiving'
							? 'saving'
							: 'idle',
			};
		},
		get saving() {
			return saving;
		},
		changed() {
			const { dirty } = core.dirty;
			const now = state();
			if (now === seen && dirty === wasDirty) return;
			const isEdit = now !== seen && dirty;
			seen = now;
			wasDirty = dirty;
			if (isEdit) document.edited();
			else document.refresh();
		},
		saved: () => document.saved(),
		setEnabled(value) {
			isEnabled = value;
			document.setEnabled(value);
			core.requestRender();
		},
		async show(version) {
			await showStored(version);
		},
		stop() {
			const last = document.status;
			document.stop();
			use.stop();
			notices.remove();
			// A host that shows the status learns that nothing is followed any more.
			if (last.state !== 'off') emit(core.host, 'live-status', { ...last, state: 'off' });
			isStopped = true;
		},
	};
}
