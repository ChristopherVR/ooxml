import type { PptxElement } from 'ooxml-core/pptx';
import { showOfficeServiceDialog } from '../../dialog/office-service-dialog';
import type { Translator } from '../i18n/translator';
import { mediaElementFromFile } from '../render/building-blocks/media-element-from-file';
import { encodeWav } from '../render/effect-sound-wav-encoder';
import type { CanvasSize } from '../types';
import { createClipRecorder } from './clip-recorder';

/** Speech at this rate takes under 3 MB a minute. */
const SAMPLE_RATE = 24_000;
const MAX_MINUTES = 10;

/**
 * What the browser recorded, as a WAV file: browsers record in formats that PowerPoint cannot play
 * (WebM), and which of the others they write differs.
 */
async function wavFile(recorded: Blob[], view: Window & typeof globalThis): Promise<File | null> {
	const context = new view.OfflineAudioContext(1, 1, SAMPLE_RATE);
	const audio = await context.decodeAudioData(await new Blob(recorded).arrayBuffer());
	if (!audio.length) return null;
	const samples = audio.getChannelData(0).slice();
	for (let channel = 1; channel < audio.numberOfChannels; channel++)
		audio.getChannelData(channel).forEach((value, at) => (samples[at]! += value));
	if (audio.numberOfChannels > 1)
		samples.forEach((value, at) => (samples[at] = value / audio.numberOfChannels));
	const bytes = encodeWav(samples, audio.sampleRate);
	return new File([bytes.slice().buffer], 'audio.wav', { type: 'audio/wav' });
}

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
		t('pptx.insert.recordAudio').replace(/\s*(?:\.{3}|…)$/u, ''),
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
			constraints: () => ({ audio: true }),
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
				const file = recorded.length ? await wavFile(recorded, view) : null;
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
