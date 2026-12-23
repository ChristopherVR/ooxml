// A picture the document only links to (`a:blip r:link` to a web address): its image where the host
// allows external content, and otherwise a frame that says why it is empty. The Draft view, the
// story previews and Print Layout all draw it here.
import type { DrawingTransform, LinkedPicture } from 'ooxml-core/docx';
import { drawingField } from 'ooxml-core/docx/ui';
import { imageRectFromCrop } from 'ooxml-core/geometry';
import { pictureAddress } from 'ooxml-core/opc';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import {
	translate,
	translateTemplate,
	type EditorLocale,
	type LocalizationKey,
} from './localization';
import { pictureTransformCss } from './picture-transform';

/** The place of a linked picture in the document. */
export interface LinkedPictureFrame {
	widthPx: number;
	heightPx: number;
	altText?: string | undefined;
	transform?: DrawingTransform | undefined;
}

/** What the host allows (`customization.allowExternalContent`) and the language of the reason. */
export interface LinkedPictureView {
	allowed: boolean;
	locale: EditorLocale;
}

/**
 * The element of a linked picture. Without the host's permission nothing is requested; with it the
 * browser loads the address without a referrer. The document can also come from a shared room, so
 * the address is checked here, where it is used.
 */
export function linkedPictureElement(
	picture: Partial<LinkedPicture>,
	frame: LinkedPictureFrame,
	{ allowed, locale }: LinkedPictureView,
): HTMLElement {
	const width = Number(frame.widthPx) || 0;
	const height = Number(frame.heightPx) || 0;
	const element = document.createElement('span');
	element.className = 'dve-linked-picture';
	Object.assign(element.style, { width: `${width}px`, height: `${height}px` });
	const url = pictureAddress(picture.url);
	const explain = (reason: LocalizationKey) => {
		element.classList.add('dve-linked-picture-blocked');
		element.style.removeProperty('transform');
		element.textContent = translate(locale, reason);
		if (url)
			element.title = translateTemplate(locale, 'This picture is linked to {address}.', {
				address: url,
			});
	};
	if (!allowed || !url) {
		explain('Linked picture (not downloaded)');
		return element;
	}
	element.style.transform = pictureTransformCss(frame.transform);
	const image = document.createElement('img');
	// Before `src`, whose assignment starts the request.
	image.setAttribute('referrerpolicy', 'no-referrer');
	image.draggable = false;
	image.alt = frame.altText ?? '';
	const shown = imageRectFromCrop(
		{ x: 0, y: 0, width, height },
		{ cropLeft: 0, cropTop: 0, cropRight: 0, cropBottom: 0, ...picture.crop },
	);
	Object.assign(image.style, {
		left: `${shown.x}px`,
		top: `${shown.y}px`,
		width: `${shown.width}px`,
		height: `${shown.height}px`,
	});
	image.addEventListener('error', () => explain('The linked picture could not be loaded.'));
	image.src = url;
	element.append(image);
	return element;
}

/** The link and the frame of an image node that is a linked picture. */
export function linkedPictureOf({
	attrs,
}: ProseMirrorNode): { picture: Partial<LinkedPicture>; frame: LinkedPictureFrame } | undefined {
	const picture = drawingField(attrs, 'linkedPicture');
	if (!picture) return undefined;
	const { widthPx, heightPx, altText, decorative } = attrs;
	return {
		picture,
		frame: {
			widthPx,
			heightPx,
			...(altText && !decorative ? { altText: String(altText) } : {}),
			transform: drawingField(attrs, 'transform'),
		},
	};
}
