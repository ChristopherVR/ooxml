import { removePictureBackgroundPatch } from 'ooxml-core/pptx';
import { createPictureRemoval } from '../../picture-removal';
import { commitPicture, pictureDialog, pictureSource } from './picture-dialog-frame';
import { AnimatedPictureError, stillPicture } from './picture-plain-raster';
import type { PictureDialogContext } from './picture-ribbon';
import { createPictureWorker, pictureDataUrl } from './picture-worker-client';

export function removePictureBackground(context: PictureDialogContext): void {
	const { host, text, picture, signal } = context;
	let worker: ReturnType<typeof createPictureWorker> | undefined;
	let original: Blob;
	const dialog = pictureDialog(
		context,
		text('pptx.pictureFormat.removeBackground', 'Remove Background'),
		() => {
			if (!surface.busy) void apply().catch(dialog.fail);
		},
		{
			apply: text('pptx.pictureFormat.keepChanges', 'Keep Changes'),
			cancel: text('pptx.pictureFormat.discard', 'Discard'),
		},
	);
	const surface = createPictureRemoval({
		doc: host.ownerDocument,
		strings: {
			picturePreview: text('pptx.pictureFormat.picturePreview', 'Picture preview'),
			markKeep: text('pptx.pictureFormat.markKeep', 'Mark Areas to Keep'),
			markRemove: text('pptx.pictureFormat.markRemove', 'Mark Areas to Remove'),
			markInstructions: text(
				'pptx.pictureFormat.markInstructions',
				'Drag to mark an area, or move with arrow keys and press Space to mark a point.',
			),
			markLimit: text('pptx.pictureFormat.markLimit', 'The picture has reached the mark limit.'),
		},
		marks: picture.imageEffects?.backgroundRemoval,
		signal,
		async remove(marks, preview) {
			const result = await worker?.send({ kind: 'remove', marks, preview });
			if (result?.kind !== 'removed') throw new Error('Background removal failed');
			return result;
		},
		ready: (ready) => dialog.sync(ready),
		status(message) {
			dialog.status.textContent = message;
		},
		fail: dialog.fail,
	});
	dialog.body.prepend(...surface.nodes);
	signal.addEventListener('abort', () => worker?.close(), { once: true });
	dialog.show();
	dialog.status.textContent = text('pptx.pictureFormat.processing', 'Processing picture…');
	void (async () => {
		const blob = await pictureSource(
			context,
			picture,
			Boolean(picture.imageEffects?.backgroundRemoval),
		);
		const still = await stillPicture(blob, signal);
		signal.throwIfAborted();
		worker = createPictureWorker(signal);
		original = (await worker.open(still)).source;
		await surface.preview();
	})().catch((error: unknown) => {
		dialog.fail();
		if (error instanceof AnimatedPictureError)
			dialog.status.textContent = text(
				'pptx.pictureFormat.animatedPicture',
				'Removing the background would stop this animated picture.',
			);
	});

	async function apply(): Promise<void> {
		const { image, removal } = await surface.finish();
		const [data, source] = await Promise.all([pictureDataUrl(image), pictureDataUrl(original)]);
		if (commitPicture(context, removePictureBackgroundPatch(picture, data, source, removal)))
			dialog.close();
		else dialog.fail();
	}
}
