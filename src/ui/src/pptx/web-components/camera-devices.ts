/**
 * The cameras of this device and the one the user chose, for a Cameo and for a camera clip. The
 * browser tells their names only after it was allowed to use one. Loaded on demand.
 */
import { readStoredViewerPrefs, writeStoredViewerPrefs } from '../render/viewer-prefs-storage';

/** Only where the browser keeps nothing: the choice then lasts as long as the page. */
let unkept: string | undefined;
const choices = new EventTarget();

/** The id of the chosen camera; `''` for the default one. */
export const cameraChoice = (): string => unkept ?? readStoredViewerPrefs().cameraId ?? '';

/** Use this camera from now on, here and in the next visit; `''` for the default one. */
export function chooseCamera(id: string): void {
	writeStoredViewerPrefs({ cameraId: id || undefined });
	unkept = (readStoredViewerPrefs().cameraId ?? '') === id ? undefined : id;
	choices.dispatchEvent(new Event('change'));
}

/** The cameras with a name; none before the browser was allowed to use one. */
export async function namedCameras(view: Window): Promise<MediaDeviceInfo[]> {
	const devices = await view.navigator.mediaDevices?.enumerateDevices?.().catch(() => []);
	return (devices ?? []).filter(({ kind, label }) => kind === 'videoinput' && label);
}

/**
 * Give `listener` the cameras and the choice, now and when a camera comes or goes or the user
 * chooses another one. `refresh` reads them again, for after the browser allowed the camera.
 */
export function watchCameras(
	view: Window,
	listener: (cameras: MediaDeviceInfo[], choice: string) => void,
): { refresh: () => void; stop: () => void } {
	const devices: MediaDevices | undefined = view.navigator.mediaDevices;
	let watching = true;
	const refresh = async () => {
		const cameras = await namedCameras(view);
		if (watching) listener(cameras, cameraChoice());
	};
	devices?.addEventListener?.('devicechange', refresh);
	choices.addEventListener('change', refresh);
	void refresh();
	return {
		refresh,
		stop() {
			watching = false;
			devices?.removeEventListener?.('devicechange', refresh);
			choices.removeEventListener('change', refresh);
		},
	};
}

/**
 * Open the chosen camera, or the default one when it is not there (`missing`). A choice stays for
 * when its camera is connected again.
 */
export async function openCamera(
	view: Window,
	audio: boolean,
	video: MediaTrackConstraints = {},
): Promise<{ stream: MediaStream; missing: boolean }> {
	const { mediaDevices } = view.navigator;
	const open = (constraints: MediaTrackConstraints) =>
		mediaDevices.getUserMedia({
			video: Object.keys(constraints).length ? constraints : true,
			audio,
		});
	const id = cameraChoice();
	if (!id) return { stream: await open(video), missing: false };
	try {
		return { stream: await open({ ...video, deviceId: { exact: id } }), missing: false };
	} catch (error) {
		const { name } = error as { name?: string };
		if (name !== 'OverconstrainedError' && name !== 'NotFoundError') throw error;
		return { stream: await open(video), missing: true };
	}
}
