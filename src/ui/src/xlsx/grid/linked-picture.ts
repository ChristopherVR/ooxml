import { pictureAddress, type LinkedPicture, type ThemePalette } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { imageRectFromCrop } from 'ooxml-core/geometry';
import { customizationOf } from '../customization';
import { h } from './dom';
import { paintPictureFrame } from './picture-frame';

type Size = { w: number; h: number };

/** Only a host that said so lets the browser contact the servers a workbook links to. */
export const linkedPicturesAllowed = (ctx: EditorContext): boolean =>
	customizationOf(ctx).allowExternalContent;

/**
 * A picture the workbook links to. Without the host's `allowExternalContent` nothing is requested
 * and the frame says so; with it the browser loads the address without a referrer.
 */
export function paintLinkedPicture(
	ctx: EditorContext,
	node: HTMLElement,
	picture: LinkedPicture,
	box: Size,
	scale = 1,
	theme?: ThemePalette,
): void {
	const doc = node.ownerDocument;
	// The model can also come from a shared room: check the address where it is used.
	const url = pictureAddress(picture.url);
	const placeholder = (text: string) => {
		node.replaceChildren(ctx.t(text));
		node.classList.add('xg-obj-unsupported');
		node.title = url ? ctx.t('This picture is linked to {address}.', { address: url }) : '';
	};
	if (!linkedPicturesAllowed(ctx) || !url) {
		placeholder('Linked picture (not downloaded)');
		return;
	}
	const frame = h(doc, 'div', '');
	Object.assign(frame.style, {
		position: 'absolute',
		inset: '0',
		transform: `rotate(${picture.rotation ?? 0}deg) scale(${picture.flipH ? -1 : 1}, ${picture.flipV ? -1 : 1})`,
	});
	// The other effects are painted in SVG, whose image element has no referrer policy: a request
	// from there could tell the server which page showed the workbook.
	const surface = paintPictureFrame(
		frame,
		{
			kind: 'image',
			anchor: { from: { row: 0, col: 0, rowOffset: 0, colOffset: 0 } },
			partName: '',
			contentType: '',
			...picture.frame,
		},
		box,
		scale,
		theme,
		true,
	);
	const img = h(doc, 'img', '', {
		alt: picture.description || ctx.t('Picture'),
		draggable: 'false',
		referrerpolicy: 'no-referrer',
	});
	const rect = imageRectFromCrop(
		{ x: 0, y: 0, width: box.w, height: box.h },
		{ cropLeft: 0, cropTop: 0, cropRight: 0, cropBottom: 0, ...picture.crop },
	);
	Object.assign(img.style, {
		position: 'absolute',
		left: `${rect.x}px`,
		top: `${rect.y}px`,
		width: `${rect.width}px`,
		height: `${rect.height}px`,
		maxWidth: 'none',
	});
	img.addEventListener('error', () => {
		if (frame.parentNode === node) placeholder('The linked picture could not be loaded.');
	});
	img.src = url;
	surface.append(img);
	node.append(frame);
}
