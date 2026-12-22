// Picture Format > Remove Background: the marking surface PowerPoint uses (`picture-removal.ts`) in
// Word's dialog. The picture is worked on in the page, nothing is sent anywhere. Loaded on first use.
import type { PictureLayerSettings } from 'ooxml-core/drawingml';
import type { OpenPicture } from '../form/picture-compression';
import { bakePicture, openPicture } from '../picture-look-bake';
import { rasterSegmentationSample, removeRasterBackground } from '../picture-raster';
import { createPictureRemoval } from '../picture-removal';
import { dialogButton } from './dialog-fields';
import {
	createDialogShell,
	dialogActions,
	isDialogOpen,
	localizeDialog,
	onDialogDismiss,
	setDialogOpen,
} from './dialog-shell';
import type { FormatDialog } from './font-dialog';
import {
	applyPictureLook,
	chosenPicture,
	hasForeignLayer,
	settingsOf,
	untouchedImage,
} from './picture-look';
import type { PictureLookDialogHost } from './picture-look-dialog';
import { lookString, lookStrings, type LookStringKey } from './picture-look-strings';

export function createPictureRemovalDialog(host: PictureLookDialogHost): FormatDialog {
	const element = createDialogShell(
		lookStrings.removeBackground[0],
		'dve-format-dialog dve-picture-removal-dialog',
	);
	const t = (key: LookStringKey) => lookString(host.locale(), key);
	let session: AbortController | undefined;
	const hide = () => {
		session?.abort();
		session = undefined;
		setDialogOpen(element, false);
		element.replaceChildren();
		host.restoreFocus();
	};
	onDialogDismiss(element, hide);

	const open = () => {
		const chosen = chosenPicture(host);
		if (!chosen || !chosen.view.editable) return;
		session?.abort();
		const controller = (session = new AbortController());
		const { signal } = controller;
		const original = untouchedImage(host, chosen);
		const settings = settingsOf(chosen.image);
		const status = document.createElement('p');
		status.className = 'dve-dialog-note';
		status.setAttribute('role', 'status');
		const cancel = dialogButton(t('discard'));
		const ok = dialogButton(t('keepChanges'), true);
		ok.disabled = true;
		cancel.addEventListener('click', hide);
		const fail = () => {
			if (signal.aborted) return;
			status.textContent = t('failed');
			ok.disabled = true;
		};
		let picture: OpenPicture | undefined;
		let sample: ImageData | undefined;
		signal.addEventListener('abort', () => picture?.bitmap.close(), { once: true });
		const surface = createPictureRemoval({
			doc: element.ownerDocument,
			strings: {
				picturePreview: t('picturePreview'),
				markKeep: t('markKeep'),
				markRemove: t('markRemove'),
				markInstructions: t('markInstructions'),
				markLimit: t('markLimit'),
			},
			marks: settings.removal,
			signal,
			async remove(marks, preview) {
				if (!picture) throw new Error('Picture is unavailable');
				sample ??= rasterSegmentationSample(picture.bitmap);
				return removeRasterBackground(picture.bitmap, sample, marks, preview);
			},
			ready: (ready) => {
				ok.disabled = !ready;
			},
			status: (text) => {
				status.textContent = text;
			},
			fail,
		});
		const apply = async () => {
			if (!original || !picture) return;
			status.textContent = t('processing');
			const { image, removal } = await surface.finish();
			const next: PictureLayerSettings = { ...settings, removal };
			const { removal: _done, ...rest } = next;
			// What else is drawn into the picture is drawn over the picture without its background.
			const baked = Object.keys(rest).length
				? await bakePicture(element.ownerDocument, picture, next, chosen.image.widthPx)
				: { image, removal };
			signal.throwIfAborted();
			const outcome = await applyPictureLook(host, chosen, { settings: next }, baked);
			if (signal.aborted) return;
			if (outcome === 'changed') status.textContent = t('changed');
			else hide();
		};
		ok.addEventListener('click', () => {
			if (!surface.busy) void apply().catch(fail);
		});
		element.replaceChildren(...surface.nodes, status, dialogActions(cancel, ok));
		localizeDialog(element, host.locale());
		(element as unknown as { heading: string }).heading = t('removeBackground');
		setDialogOpen(element, true);
		cancel.focus();
		if (!original) {
			for (const node of surface.nodes) node.hidden = true;
			status.textContent = t(hasForeignLayer(chosen.image) ? 'wordLayer' : 'rasterOnly');
			return;
		}
		status.textContent = t('processing');
		void (async () => {
			const opened = await openPicture(original.bytes);
			if (signal.aborted) return opened.bitmap.close();
			picture = opened;
			await surface.preview();
		})().catch(fail);
	};
	return {
		element,
		open,
		close() {
			if (isDialogOpen(element)) hide();
		},
		setLocale() {},
		get isOpen() {
			return isDialogOpen(element);
		},
	};
}
