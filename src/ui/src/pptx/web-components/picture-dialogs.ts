import {
	changedPictureFrame,
	naturalSizeAtDensity,
	pictureBorderPatch,
	readPictureDensity,
	readVectorOrTiffHeader,
	removePictureBackgroundPatch,
	replacePicturePatch,
	resetPicturePatch,
} from 'ooxml-core/pptx';
import { defineSelect, type OfficeUiSelect } from '../../form/select';
import { pictureFileSize } from '../render/picture-replacement';
import { STROKE_DASH_OPTIONS } from '../render/stroke-dash-options';
import {
	commitPicture,
	pictureDialog,
	pictureField,
	pictureOwnBytes,
	pictureSource,
	pictureSvgSource,
} from './picture-dialog-frame';
import type { PictureDialogCommand, PictureDialogContext } from './picture-ribbon';
import { plainRasterSize, svgPictureSize, usablePicture } from './picture-plain-raster';
import { createPictureWorker, pictureDataUrl } from './picture-worker-client';
import { MAX_PICTURE_MARKS } from './picture-segmentation';

export function runPictureDialog(
	action: PictureDialogCommand,
	context: PictureDialogContext,
): void {
	switch (action) {
		case 'changePicture':
			changePicture(context);
			break;
		case 'resetPicture':
		case 'resetSize':
			void resetPicture(context, action === 'resetSize');
			break;
		case 'border':
			editPictureBorder(context);
			break;
		case 'compress':
			void import('./picture-compress-dialog').then(({ compressPictures }) => {
				if (!context.signal.aborted) compressPictures(context);
			}, context.cancel);
			break;
		case 'layout':
			void import('./picture-layout-dialog').then(({ choosePictureLayout }) => {
				if (!context.signal.aborted) void choosePictureLayout(context);
			}, context.cancel);
			break;
		case 'removeBackground':
			void import('./picture-removal-dialog').then(({ removePictureBackground }) => {
				if (!context.signal.aborted) removePictureBackground(context);
			}, context.cancel);
			break;
	}
}

function changePicture(context: PictureDialogContext): void {
	const { host, text, signal } = context;
	const input = host.ownerDocument.createElement('input');
	input.type = 'file';
	input.accept =
		'image/png,image/jpeg,image/gif,image/tiff,image/webp,image/bmp,image/svg+xml,image/x-emf,image/x-wmf,.png,.jpg,.jpeg,.gif,.tif,.tiff,.webp,.bmp,.svg,.emf,.wmf';
	const dialog = pictureDialog(
		context,
		text('pptx.pictureFormat.changePicture', 'Change Picture'),
		() => {
			const file = input.files?.[0];
			if (!file) return;
			dialog.sync(false);
			input.disabled = true;
			void (async () => {
				const worker = createPictureWorker(signal);
				try {
					const picture = context.picture;
					const removal = picture.imageEffects?.backgroundRemoval;
					const usable = await usablePicture(file, Boolean(removal), signal);
					const data =
						'data' in usable
							? usable.data
							: await pictureDataUrl((await worker.open(usable.png)).source);
					const patch = replacePicturePatch(data);
					// Removing the background needs the pixels, so that shows the PNG.
					if ('svg' in usable && usable.svg && !removal) patch.svgData = usable.svg;
					// A vector picture has no background to remove; a TIFF's is removed from its pixels.
					const vector = 'vector' in usable && usable.vector === true;
					const removes = removal && !vector;
					if ('source' in usable && !removes) patch.imageSourceData = usable.source;
					if (picture.imageEffects) {
						patch.imageEffects = { ...picture.imageEffects };
						delete patch.imageEffects.artisticPrerenderedEffect;
						delete patch.imageEffects.prerenderedCorrections;
						delete patch.imageEffects.originalImageRelId;
						if (vector) delete patch.imageEffects.backgroundRemoval;
					}
					if (removes) {
						const result = await worker.send({
							kind: 'remove',
							marks: {
								foreground: (removal.foregroundMarks ?? []).slice(0, MAX_PICTURE_MARKS),
								background: (removal.backgroundMarks ?? []).slice(0, MAX_PICTURE_MARKS),
							},
							preview: false,
						});
						if (result.kind !== 'removed') throw new Error('Cannot apply background removal');
						Object.assign(
							patch,
							removePictureBackgroundPatch(
								{ ...picture, imageEffects: patch.imageEffects },
								await pictureDataUrl(result.image),
								data,
								result.removal,
							),
						);
					}
					const size = await pictureFileSize(file, await pictureDataUrl(file));
					signal.throwIfAborted();
					if (size) Object.assign(patch, changedPictureFrame(picture, size));
					if (commitPicture(context, patch)) dialog.close();
					else dialog.fail();
				} finally {
					worker.close();
					input.disabled = false;
				}
			})().catch(dialog.fail);
		},
	);
	input.addEventListener('change', () => dialog.sync(Boolean(input.files?.length)));
	dialog.body.prepend(
		pictureField(
			input,
			text(
				'pptx.pictureFormat.choosePicture',
				'Choose a PNG, JPEG, GIF, TIFF, WebP, BMP, SVG, EMF or WMF picture',
			),
		),
	);
	dialog.show();
}

async function resetPicture(context: PictureDialogContext, resize: boolean): Promise<void> {
	const { text, picture, signal } = context;
	const title = resize
		? text('pptx.pictureFormat.resetSize', 'Reset Picture & Size')
		: text('pptx.pictureFormat.resetPicture', 'Reset Picture');
	const dialog = pictureDialog(context, title, () => dialog.close());
	dialog.status.textContent = text('pptx.pictureFormat.processing', 'Processing picture…');
	dialog.show();
	try {
		const hasOriginal = Boolean(picture.imageEffects?.backgroundRemoval);
		const svg = !hasOriginal && Boolean(picture.svgData || picture.svgPath);
		// An EMF, WMF or TIFF has a size of its own, which the drawing of it does not keep.
		const own = resize && !hasOriginal && !svg && (await pictureOwnBytes(context, picture));
		const header = own ? readVectorOrTiffHeader(own) : undefined;
		signal.throwIfAborted();
		if (header?.width && header.height) {
			const size = { width: header.width, height: header.height };
			if (commitPicture(context, resetPicturePatch(picture, { size }))) dialog.close();
			else dialog.fail();
			return;
		}
		const source = svg
			? await pictureSvgSource(context, picture)
			: await pictureSource(context, picture, hasOriginal);
		signal.throwIfAborted();
		// The pixels, at the resolution the file states, as PowerPoint sizes a picture.
		const density = readPictureDensity(new Uint8Array(await source.arrayBuffer()));
		const plain = svg || hasOriginal ? undefined : await plainRasterSize(source);
		const size = svg ? await svgPictureSize(source) : plain && naturalSizeAtDensity(plain, density);
		if (size) {
			if (commitPicture(context, resetPicturePatch(picture, resize ? { size } : {})))
				dialog.close();
			else dialog.fail();
			return;
		}
		const worker = createPictureWorker(signal);
		try {
			const { source: validated, width, height } = await worker.open(source);
			const patch = resetPicturePatch(picture, {
				...(hasOriginal && { original: await pictureDataUrl(validated) }),
				...(resize && { size: naturalSizeAtDensity({ width, height }, density) }),
			});
			if (commitPicture(context, patch)) dialog.close();
			else dialog.fail();
		} finally {
			worker.close();
		}
	} catch {
		dialog.fail();
	}
}

function editPictureBorder(context: PictureDialogContext): void {
	const { host, picture, text } = context;
	const doc = host.ownerDocument;
	const color = doc.createElement('input');
	color.type = 'color';
	const stroke = picture.shapeStyle?.strokeColor;
	color.value = stroke && /^#[\da-f]{6}$/iu.test(stroke) ? stroke : '#000000';
	const weight = doc.createElement('input');
	weight.type = 'number';
	weight.min = '0';
	weight.max = '75';
	weight.step = 'any';
	weight.required = true;
	weight.value = String(Math.round((picture.shapeStyle?.strokeWidth || 4 / 3) * 75) / 100);
	defineSelect(doc.defaultView!.customElements);
	const dash = doc.createElement('office-ui-select') as OfficeUiSelect;
	dash.options = STROKE_DASH_OPTIONS.filter(({ value }) => value !== 'custom').map((option) => ({
		value: option.value,
		label: text(option.i18nKey, option.label),
	}));
	dash.value = picture.shapeStyle?.strokeDash ?? 'solid';
	const dialog = pictureDialog(context, text('pptx.pictureFormat.border', 'Picture Border'), () => {
		const selected = STROKE_DASH_OPTIONS.find((option) => option.value === dash.value);
		if (!selected || !weight.validity.valid) return;
		if (
			commitPicture(
				context,
				pictureBorderPatch(picture, {
					color: color.value,
					width: (weight.valueAsNumber * 4) / 3,
					dash: selected.value,
				}),
			)
		)
			dialog.close();
		else dialog.fail();
	});
	weight.addEventListener('input', () => dialog.sync(weight.validity.valid));
	dialog.body.prepend(
		pictureField(color, text('pptx.pictureFormat.borderColor', 'Color')),
		pictureField(weight, text('pptx.pictureFormat.borderWeight', 'Weight (pt)')),
		pictureField(dash, text('pptx.strokeEffects.strokeDash', 'Dashes')),
	);
	dialog.show();
	dialog.sync(true);
}
