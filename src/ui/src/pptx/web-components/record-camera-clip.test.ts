// @vitest-environment jsdom
import { roomSpace } from 'ooxml-core/pptx/editor/render/collaboration-sync';
import { afterEach, expect, it, vi } from 'vitest';
import type { OfficeUiCheckbox } from '../../form/checkbox';
import { recordCameraClip } from './record-camera-clip';
import type { RecordTarget } from '../render/ribbon-record-commands';
import { chooseCamera } from './camera-devices';
import { framedCamera } from './camera-frame';
import { mediaElementFromFile } from '../render/building-blocks/media-element-from-file';

vi.mock('../render/building-blocks/media-element-from-file', () => ({
	mediaElementFromFile: vi.fn(),
}));
vi.mock('ooxml-core/pptx/editor/render/collaboration-sync', async (importOriginal) => ({
	...(await importOriginal<object>()),
	roomSpace: vi.fn(() => undefined),
}));
vi.mock('./camera-frame', () => ({
	framedCamera: vi.fn(async (stream: MediaStream) => stream),
	videoPicture: () => 'data:image/png;base64,picture',
}));

afterEach(() => {
	document.body.replaceChildren();
	vi.unstubAllGlobals();
	vi.clearAllMocks();
	cameras.length = 0;
	chooseCamera('');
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

const cameras: { kind: string; deviceId: string; label: string }[] = [];

function setup(over: Partial<RecordTarget> = {}, live?: () => RecordTarget) {
	const stop = vi.fn();
	const stream = { getTracks: () => [{ stop }] };
	const getUserMedia = vi.fn().mockResolvedValue(stream);
	vi.stubGlobal('navigator', {
		mediaDevices: Object.assign(new EventTarget(), {
			getUserMedia,
			enumerateDevices: async () => cameras,
		}),
	});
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
	recordCameraClip(host, initial, live ?? (() => initial), (key) => key);
	const dialog = host.querySelector('office-ui-dialog')!;
	return {
		host,
		dialog,
		button: dialog.querySelector<HTMLButtonElement>('button:not(p button)')!,
		stop,
		insert,
		getUserMedia,
	};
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

it('inserts into a slide that others changed meanwhile, but not into another presentation', async () => {
	vi.mocked(mediaElementFromFile).mockResolvedValue(CLIP);
	const insert = vi.fn();
	const changed = (): RecordTarget => ({
		slides: [{ id: 'slide', rId: 'rId1', slideNumber: 1, elements: [] }],
		...{ slideIndex: 0, canvasSize: { width: 800, height: 600 }, insert },
	});
	const record = async () => {
		let isChanged = false;
		const own = changed();
		const ui = setup(own, () => (isChanged ? changed() : own));
		ui.button.click();
		await vi.waitFor(() => expect(ui.button.textContent).toBe('pptx.record.stopAndInsert'));
		isChanged = true;
		ui.button.click();
		await vi.waitFor(() => expect(ui.dialog.open).toBe(false));
		expect(ui.stop).toHaveBeenCalled();
	};
	await record();
	expect(insert).not.toHaveBeenCalled();
	vi.mocked(roomSpace).mockReturnValue({ left: 1000, hostStoresFiles: false });
	await record();
	vi.mocked(roomSpace).mockReturnValue(undefined);
	expect(insert).toHaveBeenCalledOnce();
});

it('turns the camera off when its picture cannot be prepared and the slide is gone', async () => {
	vi.mocked(framedCamera).mockRejectedValueOnce(new Error('no picture'));
	const cameo = {
		...{ id: 'cam', type: 'image' as const, liveFeed: true },
		...{ x: 0, y: 0, width: 200, height: 100 },
	};
	const slides = [{ id: 'slide', rId: 'rId1', slideNumber: 1, elements: [cameo] }];
	const own = { slides, commitSlides: vi.fn(), insert: vi.fn() };
	let looks = 0;
	const at = { slideIndex: 0, canvasSize: { width: 800, height: 600 } };
	const ui = setup(own, () => ({ ...own, ...at, slides: ++looks > 1 ? [] : slides }));
	ui.button.click();
	await vi.waitFor(() => expect(ui.stop).toHaveBeenCalledOnce());
	expect(ui.dialog.open).toBe(false);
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

it('asks for the names of the cameras first, then records with the one picked', async () => {
	const ui = setup();
	const ask = [...ui.dialog.querySelectorAll('button')].find(
		({ textContent }) => textContent === 'pptx.cameo.chooseCamera',
	)!;
	const select = ui.dialog.querySelector('pptx-ui-select')!;
	const list = select.shadowRoot!;
	expect(select.closest('label')!.hidden).toBe(true);
	cameras.push({ kind: 'videoinput', deviceId: 'desk', label: 'Desk' });
	ask.focus();
	ask.click();
	await vi.waitFor(() => expect(select.closest('label')!.hidden).toBe(false));
	expect(ui.stop).toHaveBeenCalledOnce();
	expect(ask.hidden).toBe(true);
	expect(list.activeElement).toBe(list.querySelector('button'));
	expect(list.activeElement!.getAttribute('aria-label')).toBe('pptx.cameo.camera');
	list.querySelector('button')!.click();
	const options = [...list.querySelectorAll<HTMLElement>('.option')];
	expect(options.map(({ textContent }) => textContent?.trim())).toEqual([
		...['pptx.cameo.defaultCamera', 'Desk'],
	]);
	options[1]!.click();
	// A camera that is plugged in joins the list, which keeps the choice.
	cameras.push({ kind: 'videoinput', deviceId: 'lid', label: 'Lid' });
	navigator.mediaDevices.dispatchEvent(new Event('devicechange'));
	await vi.waitFor(() => expect(select.options).toHaveLength(3));
	expect(select.value).toBe('desk');
	ui.button.click();
	await vi.waitFor(() => expect(ui.button.textContent).toBe('pptx.record.stopAndInsert'));
	expect(ui.getUserMedia).toHaveBeenLastCalledWith({
		...{ video: { deviceId: { exact: 'desk' } }, audio: false },
	});
	expect(select.disabled).toBe(true);
	expect(list.querySelector('button')!.disabled).toBe(true);
	ui.dialog.close();
});

it('records with the default camera and says so when the chosen one is gone', async () => {
	chooseCamera('desk');
	const ui = setup();
	ui.getUserMedia.mockRejectedValueOnce(
		Object.assign(new Error('gone'), { name: 'OverconstrainedError' }),
	);
	ui.button.click();
	await vi.waitFor(() => expect(ui.button.textContent).toBe('pptx.record.stopAndInsert'));
	expect(ui.getUserMedia).toHaveBeenLastCalledWith({ video: true, audio: false });
	expect(ui.dialog.textContent).toContain('pptx.cameo.cameraMissing');
	ui.dialog.close();
});
