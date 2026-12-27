import { createEditorId, parseDataUrlToBytes } from 'ooxml-core/pptx';
import type { OlePptxElement, PptxElement } from 'ooxml-core/pptx';

import { pickLocalModelObject } from '../../form/local-model-object';
import {
	fittedObjectSize,
	openOfficeObject,
	pickOfficeObject,
	type OpenOfficeObject,
} from '../../office-object/index';
import type { SlideObjectPorts } from '../object-opening';
import { findCanvasElementNode } from '../render/canvas-element-node';
import { buildOleContentUpdatePatch } from '../render/ole-edit-model';
import { editSlideObjectText } from '../render/slide-keyboard-focus';
import type { CanvasSize } from '../types';
import type { InsertText } from './ribbon-graphic-insert';

/** How long a new object may take to appear on the slide before it is left unopened. */
const SHOWN_WITHIN_MS = 3000;
/** A new object covers no more of the slide than this. */
const SLIDE_SHARE = 0.8;

export async function pickLocalObject(
	host: HTMLElement,
	canvas: CanvasSize,
	kind: 'model3d' | 'object',
	text: InsertText,
): Promise<PptxElement | undefined> {
	return kind === 'model3d' ? pickModel(host, canvas, text) : pickObject(host, canvas, text);
}

async function pickModel(
	host: HTMLElement,
	canvas: CanvasSize,
	text: InsertText,
): Promise<PptxElement | undefined> {
	const picked = await pickLocalModelObject(host, 'model3d', {
		heading: text('pptx.insert.models3d', '3D Models'),
		browse: text('pptx.backstage.browseDevice', 'Browse this device'),
		close: text('pptx.common.close', 'Close'),
		cancel: text('pptx.common.cancel', 'Cancel'),
		insert: text('pptx.common.insert', 'Insert'),
		error: text(
			'pptx.insert.models3dError',
			'This model cannot be inserted. Choose one valid GLB 2.0, OBJ, STL, PLY or 3MF file, up to 32 MB.',
		),
		hint: text(
			'pptx.insert.models3dHint',
			'For an OBJ model, select its MTL file and pictures with it. FBX files are not supported.',
		),
		partial: text(
			'pptx.insert.models3dPartial',
			'Some of this model, such as textures, materials or curves, could not be converted and is left out.',
		),
	});
	if (picked?.kind !== 'model3d') return undefined;
	const size = Math.min(canvas.width, canvas.height) * 0.45;
	return {
		...centred(canvas, size, size),
		id: createEditorId('model3d'),
		name: picked.name,
		type: 'model3d',
		modelMimeType: picked.mime,
		modelData: await asDataUrl(picked.bytes, picked.mime),
		posterImage: picked.preview,
		scene: { transform: { meterPerModelUnit: picked.metersPerModelUnit }, lights: [] },
	};
}

const centred = (canvas: CanvasSize, width: number, height: number) => ({
	x: (canvas.width - width) / 2,
	y: (canvas.height - height) / 2,
	width,
	height,
});

/** Insert > Object: Create New or Create from File. A new object is opened for editing at once. */
async function pickObject(
	host: HTMLElement,
	canvas: CanvasSize,
	text: InsertText,
): Promise<PptxElement | undefined> {
	const picked = await pickOfficeObject(host, { heading: text('pptx.insert.object', 'Object') });
	if (!picked) return undefined;
	const { format, preview, name } = picked;
	const { width, height } = fittedObjectSize(
		preview,
		canvas.width * SLIDE_SHARE,
		canvas.height * SLIDE_SHARE,
	);
	const id = createEditorId('object');
	if (picked.created) void openWhenShown(host, id);
	return {
		...centred(canvas, width, height),
		id,
		name,
		type: 'ole',
		oleProgId: format.progId,
		oleObjectType: format.type,
		oleName: name,
		oleFileExtension: format.extension,
		oleEmbeddedFileName: fileName(name, format.extension),
		oleEmbeddedMimeType: format.mime,
		oleShowAsIcon: !preview.showContent,
		oleEmbeddedData: await asDataUrl(picked.bytes, format.mime),
		previewImageData: await asDataUrl(preview.png, 'image/png'),
	};
}

const fileName = (name: string, extension: string): string =>
	name.toLowerCase().endsWith(`.${extension}`) ? name : `${name}.${extension}`;

/** Opens the new object the way a double click does, once the binding has drawn it. */
async function openWhenShown(host: HTMLElement, id: string): Promise<void> {
	const root = host.closest<HTMLElement>('[data-pptx-editor-chrome]') ?? host.ownerDocument;
	const until = Date.now() + SHOWN_WITHIN_MS;
	while (Date.now() < until) {
		await new Promise((resolve) => setTimeout(resolve, 50));
		if (!findCanvasElementNode(root, id, { canvasOnly: true })) continue;
		editSlideObjectText(root, id);
		return;
	}
}

/** Opens the file of an embedded object, and stores what its editor saves as one undo step. */
export async function openEmbeddedObject(
	host: HTMLElement,
	element: OlePptxElement,
	{ find, update, translate }: SlideObjectPorts,
): Promise<void> {
	const { id } = element;
	const bytes = parseDataUrlToBytes(element.oleEmbeddedData ?? '')?.bytes;
	const kind = element.oleFileExtension?.toLowerCase() as OpenOfficeObject['kind'];
	if (!bytes) return;
	let stored = element.oleEmbeddedData;
	await openOfficeObject(host, {
		path: element.oleTarget ?? `ppt/embeddings/${id}.${kind}`,
		name: element.oleName || element.oleEmbeddedFileName || element.name || kind,
		kind,
		bytes,
		asIcon: element.oleShowAsIcon === true,
		// The text of a workbook, a document and a presentation can be changed here even so.
		...(kind === 'vsdx' ? {} : { contentCommand: translate('pptx.ole.editContent') }),
		apply: async ({ bytes: file, preview, scaleX, scaleY }) => {
			const { replaceOleFile } = await import('../render/ole-content-tools');
			const current = find(id);
			// Someone else, or an undo, changed the file meanwhile: neither version may be lost.
			if (current?.type !== 'ole' || current.oleEmbeddedData !== stored) return false;
			const next = await replaceOleFile(current, file, current.oleEmbeddedFileName);
			const previewImageData = await asDataUrl(preview, 'image/png');
			const live = find(id);
			if (live?.type !== 'ole' || live.oleEmbeddedData !== stored) return false;
			stored = next.oleEmbeddedData;
			update(id, {
				...buildOleContentUpdatePatch(next),
				previewImageData,
				...(scaleX === 1 && scaleY === 1
					? {}
					: { width: live.width * scaleX, height: live.height * scaleY }),
			});
			return true;
		},
	});
}

function asDataUrl(bytes: ArrayBuffer | Uint8Array, type: string): Promise<string> {
	return new Promise((resolve, reject) => {
		const reader = new FileReader();
		reader.onload = () => resolve(String(reader.result));
		reader.onerror = () => reject(reader.error);
		reader.readAsDataURL(new Blob([bytes as BlobPart], { type }));
	});
}
