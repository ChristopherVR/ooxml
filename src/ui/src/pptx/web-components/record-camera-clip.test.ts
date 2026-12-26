// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import type { OfficeUiCheckbox } from '../../form/checkbox';
import { recordCameraClip } from './record-camera-clip';
import type { RecordTarget } from '../render/ribbon-record-commands';
import { framedCamera } from './camera-frame';
import { mediaElementFromFile } from '../render/building-blocks/media-element-from-file';

vi.mock('../render/building-blocks/media-element-from-file', () => ({
	mediaElementFromFile: vi.fn(),
}));
vi.mock('./camera-frame', () => ({
	framedCamera: vi.fn(async (stream: MediaStream) => stream),
	videoPicture: () => 'data:image/png;base64,picture',
}));

afterEach(() => {
	document.body.replaceChildren();
	vi.unstubAllGlobals();
	vi.clearAllMocks();
});

class TestRecorder extends EventTarget {
	static last: TestRecorder | undefined;
	static isTypeSupported = (type: string) => type === 'video/mp4';
	state: RecordingState = 'inactive';
	start() {
		TestRecorder.last = this;
		this.state = 'recording';
	}
	stop() {
		this.state = 'inactive';
		const event = Object.assign(new Event('dataavailable'), { data: new Blob(['clip']) });
		this.dispatchEvent(event);
		this.dispatchEvent(new Event('stop'));
	}
}

function setup(over: Partial<RecordTarget> = {}) {
	const stop = vi.fn();
	const stream = { getTracks: () => [{ stop }] };
	const getUserMedia = vi.fn().mockResolvedValue(stream);
	vi.stubGlobal('navigator', { mediaDevices: { getUserMedia } });
	vi.stubGlobal('MediaRecorder', TestRecorder);
	const host = document.createElement('div');
	document.body.append(host);
	const insert = vi.fn();
	const initial: RecordTarget = {
		slides: [{ id: 'slide', rId: 'rId1', slideNumber: 1, elements: [] }],
		slideIndex: 0,
		canvasSize: { width: 800, height: 600 },
		insert,
		...over,
	};
	recordCameraClip(
		host,
		initial,
		() => initial,
		(key) => key,
	);
	const dialog = host.querySelector('office-ui-dialog')!;
	return { host, dialog, button: dialog.querySelector('button')!, stop, insert, getUserMedia };
}

it('requests camera permission only on Record and embeds the clip on Stop and Insert', async () => {
	const clip = {
		id: 'video',
		type: 'media' as const,
		mediaType: 'video' as const,
		x: 0,
		y: 0,
		width: 20,
		height: 20,
	};
	vi.mocked(mediaElementFromFile).mockResolvedValue(clip);
	const ui = setup();
	expect(ui.getUserMedia).not.toHaveBeenCalled();
	ui.button.click();
	await vi.waitFor(() => expect(ui.button.textContent).toBe('pptx.record.stopAndInsert'));
	expect(ui.getUserMedia).toHaveBeenCalledExactlyOnceWith({ video: true, audio: false });
	ui.button.click();
	await vi.waitFor(() =>
		expect(ui.insert).toHaveBeenCalledWith(
			expect.objectContaining({
				...clip,
				name: 'pptx.record.cameraClip',
				extensionXml: [expect.objectContaining({ uri: 'urn:ooxml:powerpoint:camera-clip' })],
			}),
		),
	);
	expect(ui.stop).toHaveBeenCalledOnce();
	expect(vi.mocked(mediaElementFromFile).mock.calls[0]?.[0].type).toBe('video/mp4');
});

it('stops capture and discards the recording when the dialog is closed', async () => {
	const ui = setup();
	ui.dialog.querySelector<OfficeUiCheckbox>('pptx-ui-checkbox')!.checked = true;
	ui.button.click();
	await vi.waitFor(() => expect(ui.button.textContent).toBe('pptx.record.stopAndInsert'));
	expect(ui.getUserMedia).toHaveBeenCalledExactlyOnceWith({ video: true, audio: true });
	ui.dialog.close();
	expect(ui.stop).toHaveBeenCalledOnce();
	expect(ui.insert).not.toHaveBeenCalled();
	expect(mediaElementFromFile).not.toHaveBeenCalled();
});

const CLIP = {
	...{ id: 'video', type: 'media' as const, mediaType: 'video' as const },
	...{ x: 0, y: 0, width: 640, height: 360 },
};

it('records in the shape of the Cameo and takes its place in one step', async () => {
	vi.mocked(mediaElementFromFile).mockResolvedValue(CLIP);
	const commitSlides = vi.fn();
	const cameo = {
		...{ id: 'cam', type: 'image' as const, liveFeed: true, shapeType: 'ellipse' },
		...{ x: 500, y: 300, width: 200, height: 100 },
	};
	const other = { id: 'other', rId: 'rId2', slideNumber: 2, elements: [] };
	const slides = [{ id: 'slide', rId: 'rId1', slideNumber: 1, elements: [cameo] }, other];
	const ui = setup({ slides, commitSlides });
	expect(ui.dialog.textContent).toContain('pptx.record.intoCameo');
	ui.button.click();
	await vi.waitFor(() => expect(ui.button.textContent).toBe('pptx.record.stopAndInsert'));
	expect(ui.getUserMedia).toHaveBeenCalledWith({ video: { aspectRatio: 2 }, audio: false });
	expect(framedCamera).toHaveBeenCalledWith(expect.anything(), 2, document);
	ui.dialog.querySelector('video')!.dispatchEvent(new Event('timeupdate'));
	ui.button.click();
	await vi.waitFor(() => expect(commitSlides).toHaveBeenCalledOnce());
	const [placed, untouched] = commitSlides.mock.calls[0]![0];
	expect(untouched).toBe(other);
	expect(placed.elements).toHaveLength(1);
	expect(placed.elements[0]).toMatchObject({
		...{ id: 'video', type: 'media', shapeType: 'ellipse', x: 500, width: 200, height: 100 },
		...{ startMode: 'auto', posterFrameData: 'data:image/png;base64,picture' },
	});
	expect(ui.insert).not.toHaveBeenCalled();
});

it('keeps what was recorded when the camera goes away', async () => {
	vi.mocked(mediaElementFromFile).mockResolvedValue(CLIP);
	const ui = setup();
	ui.button.click();
	await vi.waitFor(() => expect(ui.button.textContent).toBe('pptx.record.stopAndInsert'));
	TestRecorder.last!.stop();
	await vi.waitFor(() => expect(ui.insert).toHaveBeenCalledOnce());
	expect(ui.stop).toHaveBeenCalledOnce();
});
