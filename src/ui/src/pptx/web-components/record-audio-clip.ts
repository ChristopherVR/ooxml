import type { PptxElement } from 'ooxml-core/pptx';
import { showOfficeServiceDialog } from '../../dialog/office-service-dialog';
import type { Translator } from '../i18n/translator';
import { mediaElementFromFile } from '../render/building-blocks/media-element-from-file';
import type { CanvasSize } from '../types';
import { createClipRecorder } from './clip-recorder';
import { recordedWav } from './recorded-wav';

const MAX_MINUTES = 10;

/**
 * Insert > Audio > Record Audio: a dialog that records the microphone. Resolves the audio object to
 * insert, or `undefined` when the reader closes the dialog.
 */
export function recordAudioClip(
	host: HTMLElement,
	canvasSize: CanvasSize,
	isCurrent: () => boolean,
	t: Translator,
): Promise<PptxElement | undefined> {
	const doc = host.ownerDocument;
	const view = doc.defaultView!;
	const dialog = showOfficeServiceDialog(
		host,
		t('pptx.insert.recordAudio')
			.replace(/(?:\.{3}|…)$/u, '')
			.trimEnd(),
		t('pptx.common.close'),
	);
	const status = doc.createElement('p');
	status.setAttribute('role', 'status');
	const hint = doc.createElement('p');
	hint.textContent = t('pptx.record.audioLimit', { minutes: MAX_MINUTES });
	const elapsed = doc.createElement('span');
	elapsed.hidden = true;
	elapsed.style.cssText = 'margin-inline-start:12px;font-variant-numeric:tabular-nums';
	let ticking: ReturnType<typeof setInterval> | undefined;
	return new Promise((resolve) => {
		dialog.addEventListener('office-dialog-close', () => resolve(undefined), { once: true });
		const control = createClipRecorder({
			host,
			dialog,
			status,
			view,
			t,
			open: (devices) => devices.getUserMedia({ audio: true }),
			streaming(stream) {
				clearInterval(ticking);
				elapsed.hidden = !stream;
				if (!stream) return;
				const started = Date.now();
				const tick = () => {
					const seconds = Math.floor((Date.now() - started) / 1000);
					elapsed.textContent = `${Math.floor(seconds / 60)}:${String(seconds % 60).padStart(2, '0')}`;
				};
				tick();
				ticking = setInterval(tick, 500);
			},
			isCurrent,
			async insert(recorded) {
				status.textContent = t('pptx.common.loading');
				const file = recorded.length ? (await recordedWav(recorded, view))?.file : undefined;
				const clip = file && (await mediaElementFromFile(file, canvasSize, doc));
				if (!clip) return false;
				// Closed while the recording was converted.
				if (dialog.open) resolve({ ...clip, name: t('pptx.record.recordedSound') });
				return true;
			},
			failure: (opened) => t(opened ? 'pptx.record.audioFailed' : 'pptx.record.microphoneFailed'),
			maxDuration: MAX_MINUTES * 60_000,
		});
		dialog.append(hint, control, elapsed, status);
		dialog.show();
	});
}
