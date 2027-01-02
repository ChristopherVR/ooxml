import type { OfficeUiDialog } from '../../dialog/dialog';
import type { Translator } from '../i18n/translator';

export interface ClipRecorderOptions {
	host: HTMLElement;
	/** Closing it discards what was recorded and turns the device off. */
	dialog: OfficeUiDialog;
	status: HTMLElement;
	view: Window & typeof globalThis;
	t: Translator;
	/** Leave out for the browser's own choice. */
	mimeType?: string | undefined;
	/** Ask the browser for the camera or the microphone. */
	open: (devices: MediaDevices) => Promise<MediaStream>;
	/** What to record of the stream that was opened, where that is not all of it. */
	prepare?: ((stream: MediaStream) => Promise<MediaStream>) | undefined;
	/** Recording started, with the stream shown, or ended. */
	streaming: (stream: MediaStream | undefined) => void;
	/** Whether the choices of the dialog can be changed. */
	idle?: ((idle: boolean) => void) | undefined;
	/** The slide the clip is for can still take it. */
	isCurrent: () => boolean;
	/** Insert what was recorded; `false` when it is of no use. */
	insert: (recorded: Blob[]) => Promise<boolean>;
	/** The message for a recording that failed; `opened` once the device was in use. */
	failure: (opened: boolean) => string;
	/** Stop and insert by itself after this many milliseconds. */
	maxDuration?: number | undefined;
}

/**
 * The Record button of a dialog, which turns into Stop and Insert while the camera or microphone
 * records. Nothing is asked of the device before the first press.
 */
export function createClipRecorder(options: ClipRecorderOptions): HTMLButtonElement {
	const { host, dialog, status, view, t } = options;
	const doc = host.ownerDocument;
	const control = doc.createElement('button');
	control.type = 'button';
	control.textContent = t('pptx.titleBar.record');

	let stream: MediaStream | undefined;
	let prepared: MediaStream | undefined;
	let recorder: MediaRecorder | undefined;
	let limit: ReturnType<typeof setTimeout> | undefined;
	let canceled = false;
	let saveRequested = false;
	const current = () => !canceled && dialog.open && host.isConnected && options.isCurrent();
	const release = () => {
		clearTimeout(limit);
		for (const track of stream?.getTracks() ?? []) track.stop();
		if (prepared !== stream) for (const track of prepared?.getTracks() ?? []) track.stop();
		stream = prepared = undefined;
		options.streaming(undefined);
	};
	const cancel = () => {
		canceled = true;
		observer.disconnect();
		view.removeEventListener('pagehide', cancel);
		const active = recorder;
		recorder = undefined;
		if (active && active.state !== 'inactive') active.stop();
		release();
	};
	const observer = new MutationObserver(() => {
		if (!dialog.isConnected) cancel();
	});
	observer.observe(doc, { childList: true, subtree: true });
	const root = host.getRootNode();
	if (root !== doc) observer.observe(root, { childList: true, subtree: true });
	view.addEventListener('pagehide', cancel, { once: true });
	dialog.addEventListener('office-dialog-close', cancel, { once: true });
	const fail = (opened = true) => {
		recorder = undefined;
		release();
		control.disabled = false;
		options.idle?.(true);
		control.textContent = t('pptx.titleBar.record');
		status.textContent = options.failure(opened);
	};
	const save = async (recorded: Blob[]) => {
		release();
		if (!current()) {
			dialog.close();
			return;
		}
		try {
			if (await options.insert(recorded)) dialog.close();
			else fail();
		} catch {
			if (current()) fail();
		}
	};
	const finish = () => {
		if (recorder?.state !== 'recording') return;
		control.disabled = true;
		saveRequested = true;
		recorder.stop();
	};
	control.addEventListener('click', async () => {
		if (recorder?.state === 'recording') {
			finish();
			return;
		}
		control.disabled = true;
		options.idle?.(false);
		status.textContent = '';
		saveRequested = false;
		let opened = false;
		try {
			stream = await options.open(view.navigator.mediaDevices);
			opened = true;
			if (!current()) {
				release();
				dialog.close();
				return;
			}
			prepared = options.prepare ? await options.prepare(stream) : stream;
			// Closed while the picture was prepared.
			if (!current()) {
				release();
				dialog.close();
				return;
			}
			options.streaming(prepared);
			const active = new view.MediaRecorder(
				prepared,
				options.mimeType ? { mimeType: options.mimeType } : {},
			);
			const recorded: Blob[] = [];
			recorder = active;
			active.addEventListener('dataavailable', ({ data }) => {
				if (data.size) recorded.push(data);
			});
			active.addEventListener(
				'error',
				() => {
					if (recorder === active) fail();
				},
				{ once: true },
			);
			active.addEventListener(
				'stop',
				() => {
					if (recorder !== active) return;
					// Also when the device went away: what came before that counts.
					if (saveRequested || recorded.length) void save(recorded);
					else fail();
				},
				{ once: true },
			);
			active.start();
			if (options.maxDuration) limit = setTimeout(finish, options.maxDuration);
			control.disabled = false;
			control.textContent = t('pptx.record.stopAndInsert');
			status.textContent = t('pptx.export.recording');
		} catch {
			if (current()) return fail(opened);
			// The slide went away meanwhile: the device must not stay on for it.
			release();
			dialog.close();
		}
	});
	return control;
}
