// A picture node's bytes on screen: its SVG original or raster part as the `<img>` source, and the
// SVG drawing that crops or recolours it when its fill needs one. The editing surface's node view
// and the read-only story previews both paint pictures here, from the same media cache.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { PICTURE_FRAME_ID, pictureFrameSvg, type ThemeCatalog } from 'ooxml-core/docx';
import { pictureNeedsSvg, pictureSvg } from '../picture-view';
import { pictureFrameElement } from './picture-frame';

/** Resolves a package part to a displayable URL (the editor's `ImageMediaCache.urlFor`). */
export type PictureSource = (partName: string, contentType: string) => string | undefined;

/** The editor's media cache as a picture view uses it: URLs, and a call when they are replaced. */
export interface PictureMedia {
	urlFor(partName: string, contentType: string): string | undefined;
	/** Called after the cache revokes its URLs because bytes arrived; returns the unsubscribe. */
	onChange(listener: () => void): () => void;
}

const json = (value: unknown) => (typeof value === 'string' ? JSON.parse(value) : undefined);

/** The node's frame markup: its border, outline shape and effects, or undefined for none. */
function frameMarkup(node: ProseMirrorNode, theme: ThemeCatalog | undefined): string | undefined {
	if (!node.attrs.effects && !node.attrs.outline && !node.attrs.geometry && !node.attrs.picture3d)
		return undefined;
	return pictureFrameSvg(
		{
			...(node.attrs.effects ? { effects: json(node.attrs.effects) } : {}),
			...(node.attrs.outline ? { outline: json(node.attrs.outline) } : {}),
			...(node.attrs.geometry ? { geometry: json(node.attrs.geometry) } : {}),
			...(node.attrs.picture3d ? { picture3d: json(node.attrs.picture3d) } : {}),
			widthPx: Number(node.attrs.widthPx),
			heightPx: Number(node.attrs.heightPx),
		},
		theme,
		PICTURE_FRAME_ID,
	);
}

/**
 * Sets `content`'s source from the node's parts and, when its fill or its frame (border, outline
 * shape, effects) needs SVG, draws that SVG after it (replacing `painted`, the one drawn before)
 * and hides the `<img>`. Returns the SVG drawn.
 */
export function paintPicture(
	content: HTMLElement,
	node: ProseMirrorNode,
	urlFor: PictureSource,
	painted?: SVGSVGElement,
	theme?: ThemeCatalog,
): SVGSVGElement | undefined {
	const src =
		(node.attrs.svgPartName && urlFor(String(node.attrs.svgPartName), 'image/svg+xml')) ||
		urlFor(String(node.attrs.partName), String(node.attrs.contentType));
	if (src) content.setAttribute('src', src);
	content.classList.toggle('dve-image-missing', !src);
	const fill =
		typeof node.attrs.pictureFill === 'string' ? JSON.parse(node.attrs.pictureFill) : undefined;
	const markup = src ? frameMarkup(node, theme) : undefined;
	const framed =
		src && markup
			? pictureFrameElement(
					content.ownerDocument,
					markup,
					PICTURE_FRAME_ID,
					fill,
					src,
					Number(node.attrs.widthPx),
					Number(node.attrs.heightPx),
					json(node.attrs.picture3d),
				)
			: undefined;
	if (framed) {
		if (painted) painted.replaceWith(framed);
		else content.after(framed);
		content.style.display = 'none';
		return framed;
	}
	if (!src || !pictureNeedsSvg(fill)) {
		if (painted) {
			painted.remove();
			content.style.removeProperty('display');
		}
		return undefined;
	}
	const next = pictureSvg(
		content.ownerDocument,
		fill,
		src,
		Number(node.attrs.widthPx),
		Number(node.attrs.heightPx),
	);
	if (painted) painted.replaceWith(next);
	else content.after(next);
	content.style.display = 'none';
	return next;
}
