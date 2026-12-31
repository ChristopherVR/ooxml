// A picture node's bytes on screen: its SVG original or raster part as the `<img>` source, and the
// SVG drawing that crops or recolours it when its fill needs one. The editing surface's node view
// and the read-only story previews both paint pictures here, from the same media cache.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import {
	PICTURE_FRAME_ID,
	pictureFrameSvg,
	pictureSchemeColors,
	type InlineImage,
	type LinkedPicture,
	type ThemeCatalog,
} from 'ooxml-core/docx';
import { drawingField } from 'ooxml-core/docx/ui';
import { pictureNeedsSvg, pictureSvg } from '../picture-view';
import type { LinkedPictureFrame } from './linked-picture';
import { pictureFrameElement } from './picture-frame';

/** What a view draws the document's pictures from (the editor's `ImageMediaCache.source`). */
export interface PictureSource {
	/** Resolves a package part to a displayable URL. */
	(partName: string, contentType: string): string | undefined;
	/** The element of a picture that the document only links to; undefined draws a placeholder. */
	linked?(picture: Partial<LinkedPicture>, frame: LinkedPictureFrame): HTMLElement | undefined;
}

/** The editor's media cache as a picture view uses it: URLs, and a call when they are replaced. */
export interface PictureMedia {
	readonly source: PictureSource;
	/**
	 * Called after the cache revokes its URLs because bytes arrived, or when a picture's drawable
	 * copy (the PNG of a TIFF) is ready; returns the unsubscribe.
	 */
	onChange(listener: () => void): () => void;
}

/** What a preview shows in place of a picture: its node, and the images only the preview has. */
export interface PreviewedPicture {
	node: ProseMirrorNode;
	source: PictureSource;
}
/** Paints a picture on the page as a preview has it, or as the document has it. */
export type PictureRepaint = (preview?: PreviewedPicture) => void;
/** By the element of a picture's view. */
export const pictureRepainters = new WeakMap<Node, PictureRepaint>();

/** The node's frame markup: its border, outline shape and effects, or undefined for none. */
function frameMarkup(
	{ attrs }: ProseMirrorNode,
	picture3d: InlineImage['picture3d'],
	theme: ThemeCatalog | undefined,
): string | undefined {
	const effects = drawingField(attrs, 'effects');
	const outline = drawingField(attrs, 'outline');
	const geometry = drawingField(attrs, 'geometry');
	if (!effects && !outline && !geometry && !picture3d) return undefined;
	return pictureFrameSvg(
		{
			...(effects && { effects }),
			...(outline && { outline }),
			...(geometry && { geometry }),
			...(picture3d && { picture3d }),
			widthPx: Number(attrs.widthPx),
			heightPx: Number(attrs.heightPx),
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
	// The page aligns the authored extent. With height:auto a stretched bitmap would
	// revert to its intrinsic ratio on load, moving the bottom edge of the drawing.
	const width = Number(node.attrs.widthPx);
	const height = Number(node.attrs.heightPx);
	if (width > 0 && height > 0) content.style.aspectRatio = `${width} / ${height}`;
	const src =
		(node.attrs.svgPartName && urlFor(String(node.attrs.svgPartName), 'image/svg+xml')) ||
		urlFor(String(node.attrs.partName), String(node.attrs.contentType));
	if (src) content.setAttribute('src', src);
	content.classList.toggle('dve-image-missing', !src);
	const fill = drawingField(node.attrs, 'pictureFill');
	const picture3d = drawingField(node.attrs, 'picture3d');
	const markup = src ? frameMarkup(node, picture3d, theme) : undefined;
	// The theme colours the picture's effects may name (a Graphics Fill, a duotone).
	const scheme = fill?.effects?.length ? pictureSchemeColors(theme) : undefined;
	const framed =
		src && markup
			? pictureFrameElement(
					content.ownerDocument,
					markup,
					PICTURE_FRAME_ID,
					fill,
					src,
					width,
					height,
					picture3d,
					scheme,
				)
			: undefined;
	if (framed) {
		if (painted) painted.replaceWith(framed);
		else content.after(framed);
		content.style.display = 'none';
		return framed;
	}
	if (!src || !fill || !pictureNeedsSvg(fill)) {
		if (painted) {
			painted.remove();
			content.style.removeProperty('display');
		}
		return undefined;
	}
	const next = pictureSvg(content.ownerDocument, fill, src, width, height, {
		...(scheme && { scheme }),
	});
	if (painted) painted.replaceWith(next);
	else content.after(next);
	content.style.display = 'none';
	return next;
}
