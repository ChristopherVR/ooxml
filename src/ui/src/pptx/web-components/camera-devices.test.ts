// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { clearStoredViewerPrefs, readStoredViewerPrefs } from '../render/viewer-prefs-storage';
import { cameraChoice, chooseCamera, openCamera, watchCameras } from './camera-devices';

const track = {} as MediaStream;
const cameras = [
	{ kind: 'videoinput', deviceId: 'front', label: 'Front' },
	{ kind: 'audioinput', deviceId: 'mic', label: 'Microphone' },
	{ kind: 'videoinput', deviceId: 'unnamed', label: '' },
];

function view(getUserMedia = vi.fn().mockResolvedValue(track)) {
	const mediaDevices = Object.assign(new EventTarget(), {
		...{ getUserMedia, enumerateDevices: vi.fn(async () => [...cameras]) },
	});
	return {
		getUserMedia,
		mediaDevices,
		window: { navigator: { mediaDevices } } as unknown as Window,
	};
}

afterEach(() => {
	chooseCamera('');
	clearStoredViewerPrefs();
	vi.restoreAllMocks();
});

it('lists the cameras the browser names, and again when one comes or another is chosen', async () => {
	const { mediaDevices, window } = view();
	const listener = vi.fn();
	const watching = watchCameras(window, listener);
	await vi.waitFor(() => expect(listener).toHaveBeenCalledWith([cameras[0]], ''));
	mediaDevices.dispatchEvent(new Event('devicechange'));
	await vi.waitFor(() => expect(listener).toHaveBeenCalledTimes(2));
	chooseCamera('front');
	await vi.waitFor(() => expect(listener).toHaveBeenLastCalledWith([cameras[0]], 'front'));
	watching.stop();
	mediaDevices.dispatchEvent(new Event('devicechange'));
	chooseCamera('');
	await Promise.resolve();
	expect(listener).toHaveBeenCalledTimes(3);
});

it('keeps the choice with the preferences, and only for the page where it cannot', () => {
	chooseCamera('front');
	expect(readStoredViewerPrefs().cameraId).toBe('front');
	clearStoredViewerPrefs();
	expect(cameraChoice()).toBe('');
	vi.spyOn(Storage.prototype, 'setItem').mockImplementation(() => {
		throw new Error('blocked');
	});
	chooseCamera('front');
	expect(readStoredViewerPrefs().cameraId).toBeUndefined();
	expect(cameraChoice()).toBe('front');
});

it('asks for the chosen camera, and for the default one only when that is not there', async () => {
	const { getUserMedia, window } = view();
	chooseCamera('front');
	expect(await openCamera(window, true, { aspectRatio: 2 })).toEqual({
		...{ stream: track, missing: false },
	});
	expect(getUserMedia).toHaveBeenCalledExactlyOnceWith({
		...{ video: { aspectRatio: 2, deviceId: { exact: 'front' } }, audio: true },
	});
	getUserMedia.mockRejectedValueOnce(Object.assign(new Error('gone'), { name: 'NotFoundError' }));
	expect((await openCamera(window, false)).missing).toBe(true);
	expect(getUserMedia).toHaveBeenLastCalledWith({ video: true, audio: false });
	expect(cameraChoice()).toBe('front');
	getUserMedia.mockClear();
	getUserMedia.mockRejectedValueOnce(Object.assign(new Error('no'), { name: 'NotAllowedError' }));
	await expect(openCamera(window, false)).rejects.toThrow('no');
	expect(getUserMedia).toHaveBeenCalledOnce();
});
