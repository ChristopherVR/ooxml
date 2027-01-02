// @vitest-environment jsdom
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { clearStoredViewerPrefs } from '../render/viewer-prefs-storage';
import { definePptxCameoPreview } from './cameo-preview';
import { cameoPicture } from './cameo-stills';
import { chooseCamera } from './camera-devices';

definePptxCameoPreview(customElements);
beforeEach(() => vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] }));
afterEach(() => {
	document.body.replaceChildren();
	chooseCamera('');
	clearStoredViewerPrefs();
	vi.useRealTimers();
	vi.restoreAllMocks();
	vi.unstubAllGlobals();
});

const camera = (deviceId: string, label: string) => ({ kind: 'videoinput', deviceId, label });

function devices(cameras = [camera('front', 'Front'), camera('desk', 'Desk')]) {
	const tracks: (EventTarget & { stop: () => void })[] = [];
	const media = Object.assign(new EventTarget(), {
		enumerateDevices: vi.fn(async () => cameras),
		getUserMedia: vi.fn(async ({ video }: MediaStreamConstraints) => {
			const id = ((video as MediaTrackConstraints).deviceId as { exact: string } | undefined)
				?.exact;
			if (id && !cameras.some(({ deviceId }) => deviceId === id))
				throw Object.assign(new Error('gone'), { name: 'OverconstrainedError' });
			const track = Object.assign(new EventTarget(), { stop: vi.fn() });
			tracks.push(track);
			return { getTracks: () => [track] };
		}),
	});
	vi.stubGlobal('navigator', { mediaDevices: media });
	return { media, tracks };
}

function mount(parent: HTMLElement = document.body) {
	const cameo = document.createElement('pptx-ui-cameo-preview');
	cameo.setAttribute('cameo-id', 'cam');
	parent.append(cameo);
	const root = cameo.shadowRoot!;
	return {
		cameo,
		root,
		button: root.querySelector('button')!,
		video: root.querySelector('video')!,
		isOn: () => root.querySelector('button')!.getAttribute('aria-pressed') === 'true',
	};
}

const pointer = (type: string, clientX: number) =>
	Object.assign(new MouseEvent(type, { bubbles: true, composed: true, clientX }), { pointerId: 1 });
const settle = () => new Promise<void>((done) => queueMicrotask(done));

it('asks for the camera only when it is turned on and lets it go with its slide', async () => {
	const { media, tracks } = devices();
	const ui = mount();
	expect(media.getUserMedia).not.toHaveBeenCalled();
	ui.button.click();
	await vi.waitFor(() => expect(ui.isOn()).toBe(true));
	expect(media.getUserMedia).toHaveBeenCalledExactlyOnceWith({ video: true, audio: false });
	ui.cameo.remove();
	await settle();
	expect(tracks[0]!.stop).toHaveBeenCalledOnce();
	document.body.append(ui.cameo);
	ui.button.click();
	await vi.waitFor(() => expect(ui.isOn()).toBe(true));
});

it('keeps the camera on while the slide is drawn again around it', async () => {
	const { media, tracks } = devices();
	const ui = mount();
	ui.button.click();
	await vi.waitFor(() => expect(ui.isOn()).toBe(true));
	const stage = document.createElement('div');
	stage.append(ui.cameo);
	document.body.append(stage);
	await settle();
	expect(ui.isOn()).toBe(true);
	expect(tracks[0]!.stop).not.toHaveBeenCalled();
	expect(media.getUserMedia).toHaveBeenCalledOnce();
});

it('stops a late stream immediately if the preview has left the document', async () => {
	const { media } = devices();
	const stop = vi.fn();
	let grant!: (stream: unknown) => void;
	media.getUserMedia.mockReturnValue(new Promise((resolve) => (grant = resolve)) as never);
	const ui = mount();
	ui.button.click();
	await vi.waitFor(() => expect(media.getUserMedia).toHaveBeenCalled());
	ui.cameo.remove();
	await settle();
	grant({ getTracks: () => [{ stop }] });
	await vi.waitFor(() => expect(stop).toHaveBeenCalledOnce());
});

it('leaves a press on the button to the editor and toggles only when it did not move', async () => {
	const { media } = devices();
	const pressed = vi.fn();
	const stage = document.createElement('div');
	stage.addEventListener('pointerdown', pressed);
	document.body.append(stage);
	const ui = mount(stage);
	ui.button.dispatchEvent(pointer('pointerdown', 10));
	window.dispatchEvent(pointer('pointerup', 60));
	expect(pressed).toHaveBeenCalledOnce();
	expect(media.getUserMedia).not.toHaveBeenCalled();
	ui.button.dispatchEvent(pointer('pointerdown', 10));
	window.dispatchEvent(pointer('pointerup', 12));
	ui.button.dispatchEvent(new MouseEvent('click', { bubbles: true, detail: 1 }));
	await vi.waitFor(() => expect(ui.isOn()).toBe(true));
	expect(media.getUserMedia).toHaveBeenCalledOnce();
});

it('keeps a press in a slide show from going on to the next slide', () => {
	devices();
	const advance = vi.fn();
	const show = document.createElement('div');
	show.setAttribute('data-pptx-presenting', '');
	show.addEventListener('pointerdown', advance);
	show.addEventListener('click', advance);
	document.body.append(show);
	const ui = mount(show);
	ui.button.dispatchEvent(pointer('pointerdown', 10));
	ui.button.dispatchEvent(new MouseEvent('click', { bubbles: true, detail: 1 }));
	expect(advance).not.toHaveBeenCalled();
});

it('changes to the camera picked in its list and remembers it', async () => {
	const { media, tracks } = devices();
	const ui = mount();
	ui.button.click();
	await vi.waitFor(() => expect(ui.isOn()).toBe(true));
	const select = await vi.waitFor(() => ui.root.querySelector('select')!);
	expect([...select.options].map(({ text }) => text.trim())).toEqual([
		...['Default camera', 'Front', 'Desk'],
	]);
	select.value = 'desk';
	select.dispatchEvent(new Event('change'));
	await vi.waitFor(() => expect(media.getUserMedia).toHaveBeenCalledTimes(2));
	expect(media.getUserMedia).toHaveBeenLastCalledWith({
		...{ video: { deviceId: { exact: 'desk' } }, audio: false },
	});
	expect(tracks[0]!.stop).toHaveBeenCalled();
	const next = mount();
	await vi.waitFor(() => expect(next.root.querySelector('select')?.value).toBe('desk'));
});

it('goes on with the default camera and says so when the chosen one is unplugged', async () => {
	const cameras = [camera('front', 'Front'), camera('desk', 'Desk')];
	const { media, tracks } = devices(cameras);
	chooseCamera('desk');
	const ui = mount();
	ui.button.click();
	await vi.waitFor(() => expect(ui.isOn()).toBe(true));
	expect(ui.root.querySelector('[role=status]')).toBeNull();
	cameras.pop();
	tracks[0]!.dispatchEvent(new Event('ended'));
	media.dispatchEvent(new Event('devicechange'));
	await vi.waitFor(() =>
		expect(ui.root.querySelector('[role=status]')?.textContent).toContain('default camera'),
	);
	expect(ui.isOn()).toBe(true);
	await vi.waitFor(() => expect(ui.root.querySelectorAll('option')).toHaveLength(2));
	vi.advanceTimersByTime(8000);
	expect(ui.root.querySelector('[role=status]')).toBeNull();
});

it('gives the thumbnails a still now and then, and takes it back when it is turned off', async () => {
	devices();
	vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({ drawImage() {} } as never);
	const toDataURL = vi.spyOn(HTMLCanvasElement.prototype, 'toDataURL');
	toDataURL.mockReturnValueOnce('data:one').mockReturnValueOnce('data:two');
	const viewer = document.createElement('div');
	viewer.setAttribute('data-pptx-editor-chrome', '');
	document.body.append(viewer);
	const ui = mount(viewer);
	Object.defineProperties(ui.video, { videoWidth: { value: 640 }, videoHeight: { value: 480 } });
	ui.button.click();
	await vi.dynamicImportSettled();
	await vi.advanceTimersByTimeAsync(0);
	expect(ui.isOn()).toBe(true);
	expect(toDataURL).not.toHaveBeenCalled();
	vi.advanceTimersByTime(600);
	expect(cameoPicture(viewer, 'cam')).toBe('data:one');
	vi.advanceTimersByTime(2999);
	expect(toDataURL).toHaveBeenCalledOnce();
	vi.advanceTimersByTime(1);
	expect(cameoPicture(viewer, 'cam')).toBe('data:two');
	ui.button.click();
	expect(cameoPicture(viewer, 'cam')).toBeUndefined();
	vi.advanceTimersByTime(10_000);
	expect(toDataURL).toHaveBeenCalledTimes(2);
});
