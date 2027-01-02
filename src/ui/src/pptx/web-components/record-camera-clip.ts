import { clipInCameo, findCameo } from 'ooxml-core/pptx/editor/render/cameo-clip';
import { roomSpace } from 'ooxml-core/pptx/editor/render/collaboration-sync';
import { CAMERA_CLIP_EXTENSION } from 'ooxml-core/pptx/editor/render/slide-operations';
import { showOfficeServiceDialog } from '../../dialog/office-service-dialog';
import type { OfficeUiCheckbox } from '../../form/checkbox';
import { pickVideoRecordingFormat, VIDEO_MIME_CANDIDATES } from '../export/video-format';
import type { Translator } from '../i18n/translator';
import { mediaElementFromFile } from '../render/building-blocks/media-element-from-file';
import type { RecordTarget } from '../render/ribbon-record-commands';
import { openCamera } from './camera-devices';
import { framedCamera, videoPicture } from './camera-frame';
import { createCameraSelect } from './camera-select';
import { createClipRecorder } from './clip-recorder';
import { definePptxCheckbox } from './office-aliases';

const POSTER_SECONDS = 0.6;
const CAMERA_FORMATS = [
	...VIDEO_MIME_CANDIDATES.filter((type) => type.startsWith('video/mp4')),
	...VIDEO_MIME_CANDIDATES.filter((type) => type.startsWith('video/webm')),
];

/**
 * Attach camera footage as an embedded video after the user chooses Stop and Insert. On a slide with
 * a Cameo it takes the Cameo's place, in its frame and style, and plays with the slide.
 */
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

	const slide = initial.slides[initial.slideIndex]!;
	const cameo = initial.commitSlides && findCameo(slide.elements);
	const ratio = cameo && cameo.width / cameo.height;
	const hint = doc.createElement('p');
	hint.textContent = cameo ? t('pptx.record.intoCameo') : '';
	hint.hidden = !cameo;
	let poster: string | undefined;
	const preview = doc.createElement('video');
	preview.autoplay = true;
	preview.muted = true;
	preview.playsInline = true;
	preview.style.maxWidth = '100%';
	preview.hidden = true;
	// An early picture, once a camera had time to find its light: it is black after the camera stops.
	preview.addEventListener('timeupdate', () => {
		if (!poster || preview.currentTime < POSTER_SECONDS) poster = videoPicture(preview) ?? poster;
	});
	definePptxCheckbox(view.customElements);
	const mic = doc.createElement('pptx-ui-checkbox') as OfficeUiCheckbox;
	const micCaption = t('pptx.record.includeMic');
	mic.setAttribute('aria-label', micCaption);
	const micLabel = doc.createElement('label');
	micLabel.append(mic, ` ${micCaption}`);
	const camera = createCameraSelect(view, t);
	/** A recording lasts, and in a shared session others may edit the slides meanwhile. */
	const isCurrent = () => {
		const live = target();
		return (
			!!live &&
			live.slides[live.slideIndex]?.id === slide.id &&
			(live.slides === initial.slides || !!roomSpace(live.slides))
		);
	};
	const control = createClipRecorder({
		host,
		dialog,
		status,
		view,
		t,
		mimeType: format.mimeType,
		async open() {
			const { stream, missing } = await openCamera(
				view,
				mic.checked,
				ratio ? { aspectRatio: ratio } : {},
			);
			camera.opened(missing);
			return stream;
		},
		prepare: async (stream) => (ratio ? framedCamera(stream, ratio, doc) : stream),
		streaming(stream) {
			if (stream) poster = undefined;
			preview.hidden = !stream;
			preview.srcObject = stream ?? null;
		},
		idle(idle) {
			mic.disabled = !idle;
			camera.enable(idle);
		},
		isCurrent,
		async insert(recorded) {
			const file = new File(recorded, `camera.${format.container}`, { type: format.blobType });
			const clip = file.size ? await mediaElementFromFile(file, initial.canvasSize, doc) : null;
			if (clip?.type !== 'media') return false;
			const live = dialog.open && host.isConnected && isCurrent() ? target() : undefined;
			if (!live) return true;
			const recordedClip = {
				...clip,
				name: heading,
				extensionXml: [CAMERA_CLIP_EXTENSION],
				...(poster && { posterFrameData: poster }),
			};
			const placed = cameo && clipInCameo(live.slides[live.slideIndex]!, recordedClip);
			if (placed && live.commitSlides)
				live.commitSlides(
					live.slides.map((other, index) => (index === live.slideIndex ? placed : other)),
				);
			else live.insert(recordedClip);
			return true;
		},
		failure: () => t('pptx.record.cameraClipFailed'),
	});
	dialog.append(hint, camera.root, micLabel, doc.createTextNode(' '), control, preview, status);
	dialog.show();
}
