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
	vi.runOnlyPendingTimers();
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
	Object.assign(new MouseEvent(type, { bubbles: true, composed: true, clientX, detail: 1 }), {
		pointerId: 1,
	});
/** The list of cameras; its options are drawn once it is open. */
const cameraList = (root: ShadowRoot) => root.querySelector('pptx-ui-select');
const shownList = (root: ShadowRoot) =>
	vi.waitFor(() => {
		const list = cameraList(root);
		if (!list) throw new Error('no list yet');
		return list;
	});
const arrow = (list: Element) => list.shadowRoot!.querySelector('button')!;
const options = (list: Element) => [...list.shadowRoot!.querySelectorAll<HTMLElement>('.option')];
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
	const list = await shownList(ui.root);
	expect(arrow(list).getAttribute('aria-label')).toBe('Camera');
	arrow(list).click();
	expect(options(list).map(({ textContent }) => textContent?.trim())).toEqual([
		...['Default camera', 'Front', 'Desk'],
	]);
	options(list)[2]!.click();
	expect(list.hasAttribute('open')).toBe(false);
	await vi.waitFor(() => expect(media.getUserMedia).toHaveBeenCalledTimes(2));
	expect(media.getUserMedia).toHaveBeenLastCalledWith({
		...{ video: { deviceId: { exact: 'desk' } }, audio: false },
	});
	expect(tracks[0]!.stop).toHaveBeenCalled();
	const next = mount();
	await vi.waitFor(() => expect(cameraList(next.root)?.value).toBe('desk'));
});

it('has no list before the cameras have names', async () => {
	devices([camera('', '')]);
	const ui = mount();
	await vi.dynamicImportSettled();
	await vi.advanceTimersByTimeAsync(0);
	expect(cameraList(ui.root)).toBeNull();
});

const PRESS = ['pointerdown', 'mousedown', 'pointerup', 'mouseup', 'click', 'dblclick'];
const REACHING = [...PRESS, 'pointermove', 'wheel', 'contextmenu', 'keydown', 'input', 'change'];

it('keeps what happens in the popup of its list from the slide', async () => {
	devices();
	const reached = vi.fn(({ type }: Event) => type);
	const stage = document.createElement('div');
	for (const type of REACHING) stage.addEventListener(type, reached);
	document.body.append(stage);
	const list = await shownList(mount(stage).root);
	const at = (target: Element, types: string[]) => {
		for (const type of types) target.dispatchEvent(pointer(type, 10));
	};
	// Closed it is only an arrow: a drag of something else passes over it.
	at(list.querySelector('svg')!, ['pointermove', 'pointerup']);
	expect(reached.mock.results.map(({ value }) => value)).toEqual(['pointermove', 'pointerup']);
	reached.mockClear();

	at(list.querySelector('svg')!, ['pointerdown', 'mousedown', 'click']);
	expect(list.hasAttribute('open')).toBe(true);
	at(
		options(list)[1]!,
		REACHING.filter((type) => type !== 'click'),
	);
	at(options(list)[1]!, ['click']);
	expect(list.value).toBe('front');
	expect(list.hasAttribute('open')).toBe(false);
	// The second click of a double click falls on the slide, where the popup was.
	at(stage, PRESS);
	expect(reached).not.toHaveBeenCalled();
	vi.advanceTimersByTime(500);
	at(stage, ['click']);
	expect(reached).toHaveBeenCalledOnce();
});

it('closes its list when the slide is drawn again, goes away or shows another Cameo', async () => {
	devices();
	const ui = mount();
	const list = await shownList(ui.root);
	const isOpen = () => list.hasAttribute('open');
	arrow(list).click();
	expect(isOpen()).toBe(true);
	const stage = document.createElement('div');
	stage.append(ui.cameo);
	document.body.append(stage);
	await settle();
	expect(isOpen()).toBe(false);
	arrow(list).click();
	expect(isOpen()).toBe(true);
	expect(options(list)).toHaveLength(3);
	ui.cameo.setAttribute('cameo-id', 'other');
	expect(isOpen()).toBe(false);
	arrow(list).click();
	ui.cameo.remove();
	expect(isOpen()).toBe(false);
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
	await vi.waitFor(() => expect(cameraList(ui.root)!.options).toHaveLength(2));
	expect(cameraList(ui.root)!.value).toBe('');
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
