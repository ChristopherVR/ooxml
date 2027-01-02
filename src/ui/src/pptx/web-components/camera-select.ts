import type { Translator } from '../i18n/translator';
import { chooseCamera, watchCameras } from './camera-devices';
import { definePptxSelect } from './office-aliases';

export interface CameraSelect {
	readonly root: HTMLElement;
	/** Whether the camera can be changed now. */
	enable(isEnabled: boolean): void;
	/** Read the names again, and say so when the chosen camera was `missing`. */
	opened(missing: boolean): void;
}

/**
 * The list of cameras in a dialog. Before the browser was ever allowed to use a camera it tells no
 * names: a button asks for that first.
 */
export function createCameraSelect(view: Window & typeof globalThis, t: Translator): CameraSelect {
	const doc = view.document;
	const root = doc.createElement('p');
	const ask = doc.createElement('button');
	ask.type = 'button';
	ask.textContent = t('pptx.cameo.chooseCamera');
	const label = doc.createElement('label');
	definePptxSelect(view.customElements);
	const select = doc.createElement('pptx-ui-select');
	select.setAttribute('aria-label', t('pptx.cameo.camera'));
	label.append(`${t('pptx.cameo.camera')} `, select);
	const message = doc.createElement('span');
	message.setAttribute('role', 'alert');
	label.hidden = true;
	root.append(ask, label, ' ', message);

	const watching = watchCameras(view, (cameras, choice) => {
		if (!root.isConnected) return watching.stop();
		const asked = (root.getRootNode() as Document | ShadowRoot).activeElement === ask;
		label.hidden = !cameras.length;
		ask.hidden = !label.hidden;
		const options = [{ deviceId: '', label: t('pptx.cameo.defaultCamera') }, ...cameras];
		select.replaceChildren(
			...options.map(({ deviceId, label: name }) => new view.Option(name, deviceId)),
		);
		select.value = cameras.some(({ deviceId }) => deviceId === choice) ? choice : '';
		if (asked && !label.hidden) select.focus();
	});
	select.addEventListener('change', () => {
		message.textContent = '';
		chooseCamera(select.value);
	});
	ask.addEventListener('click', async () => {
		message.textContent = '';
		try {
			const stream = await view.navigator.mediaDevices.getUserMedia({ video: true });
			for (const track of stream.getTracks()) track.stop();
			watching.refresh();
		} catch {
			message.textContent = t('pptx.cameo.unavailable');
		}
	});
	return {
		root,
		enable(isEnabled) {
			select.disabled = ask.disabled = !isEnabled;
		},
		opened(missing) {
			message.textContent = missing ? t('pptx.cameo.cameraMissing') : '';
			watching.refresh();
		},
	};
}
