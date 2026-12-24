import { CAMERA_CLIP_EXTENSION } from 'ooxml-core/pptx/editor/render/slide-operations';
import { showOfficeServiceDialog } from '../../dialog/office-service-dialog';
import type { OfficeUiCheckbox } from '../../form/checkbox';
import { pickVideoRecordingFormat, VIDEO_MIME_CANDIDATES } from '../export/video-format';
import type { Translator } from '../i18n/translator';
import { mediaElementFromFile } from '../render/building-blocks/media-element-from-file';
import type { RecordTarget } from '../render/ribbon-record-commands';
import { createClipRecorder } from './clip-recorder';
import { definePptxCheckbox } from './office-aliases';

const CAMERA_FORMATS = [
	...VIDEO_MIME_CANDIDATES.filter((type) => type.startsWith('video/mp4')),
	...VIDEO_MIME_CANDIDATES.filter((type) => type.startsWith('video/webm')),
];

/** Attach camera footage as an embedded video after the user chooses Stop and Insert. */
export function recordCameraClip(
	host: HTMLElement,
	initial: RecordTarget,
	target: () => RecordTarget | undefined,
	t: Translator,
): void {
	const doc = host.ownerDocument;
	const view = doc.defaultView;
	const mediaDevices = view?.navigator.mediaDevices;
	const Recorder = view?.MediaRecorder;
	const format =
		Recorder && pickVideoRecordingFormat(CAMERA_FORMATS, Recorder.isTypeSupported?.bind(Recorder));
	const heading = t('pptx.record.cameraClip');
	const dialog = showOfficeServiceDialog(host, heading, t('pptx.common.close'));
	const status = doc.createElement('p');
	status.setAttribute('role', 'status');
	if (!mediaDevices?.getUserMedia || !Recorder || !format || !view) {
		status.textContent = t('pptx.cameo.unavailable');
		dialog.append(status);
		dialog.show();
		return;
	}

	const preview = doc.createElement('video');
	preview.autoplay = true;
	preview.muted = true;
	preview.playsInline = true;
	preview.style.maxWidth = '100%';
	preview.hidden = true;
	definePptxCheckbox(view.customElements);
	const mic = doc.createElement('pptx-ui-checkbox') as OfficeUiCheckbox;
	const micCaption = t('pptx.record.includeMic');
	mic.setAttribute('aria-label', micCaption);
	const micLabel = doc.createElement('label');
	micLabel.append(mic, ` ${micCaption}`);
	const isCurrent = () => {
		const live = target();
		return live?.slides === initial.slides && live.slideIndex === initial.slideIndex;
	};
	const control = createClipRecorder({
		host,
		dialog,
		status,
		view,
		t,
		mimeType: format.mimeType,
		constraints: () => ({ video: true, audio: mic.checked }),
		streaming(stream) {
			preview.hidden = !stream;
			preview.srcObject = stream ?? null;
		},
		idle: (idle) => (mic.disabled = !idle),
		isCurrent,
		async insert(recorded) {
			const file = new File(recorded, `camera.${format.container}`, { type: format.blobType });
			const clip = file.size ? await mediaElementFromFile(file, initial.canvasSize, doc) : null;
			if (clip?.type !== 'media') return false;
			if (dialog.open && host.isConnected && isCurrent())
				target()?.insert({ ...clip, name: heading, extensionXml: [CAMERA_CLIP_EXTENSION] });
			return true;
		},
		failure: () => t('pptx.record.cameraClipFailed'),
	});
	dialog.append(micLabel, doc.createTextNode(' '), control, preview, status);
	dialog.show();
}
