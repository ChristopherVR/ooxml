// The icon, sparkline and in-cell picture of a cell in the Excel print profile. They take the size
// and place the grid gives them at 100 percent; Excel's own printed positions are not measured.
import {
	drawSvgSubtree,
	pdfPictureResource,
	type PdfImageResource,
	type PdfVectorPage,
} from '../../pdf/write';
import { parseXml } from '../../xml/index';
import type { PixelBox } from '../layout/anchors';
import { sparklineShapes } from '../layout/sparkline-markup';
import type { CellView } from '../layout/types';
import type { CellPicture } from '../rich-values';
import { iconSvg } from '../ui/grid/icon-sets';

const NO_IMAGES: ReadonlyMap<string, PdfImageResource> = new Map();
const ICON_SIZE = 16;
const ICON_INSET = 2;
/** The room the text of a left-aligned cell leaves for the icon. */
export const ICON_SLOT = 20;

/** The box of an in-cell picture: `IMAGE` sizing 0 fits, 1 fills, 2 and 3 keep a given size. */
export function cellPictureBox(picture: CellPicture, { x, y, w, h }: PixelBox): PixelBox {
	const { sizing, pixelWidth, pixelHeight } = picture;
	if (sizing === 1) return { x, y, w, h };
	const ratio = pixelWidth / pixelHeight;
	if (sizing >= 2)
		return {
			x,
			y,
			w: picture.width ?? (picture.height ? picture.height * ratio : pixelWidth),
			h: picture.height ?? (picture.width ? picture.width / ratio : pixelHeight),
		};
	const width = Math.min(w, h * ratio);
	const height = width / ratio;
	return { x: x + (w - width) / 2, y: y + (h - height) / 2, w: width, h: height };
}

/** Paints the decorations of the cells of one export; false when a picture has no printable form. */
export function cellDecorationPainter() {
	const icons = new Map<string, Element>();
	const pictures = new Map<Uint8Array, PdfImageResource | undefined>();
	const pictureOf = (bytes: Uint8Array) => {
		if (!pictures.has(bytes)) pictures.set(bytes, pdfPictureResource(bytes));
		return pictures.get(bytes);
	};
	const clipped = (page: PdfVectorPage, clip: PixelBox, paint: () => void) => {
		page.save();
		page.rect(clip.x, clip.y, clip.w, clip.h);
		page.op('W n');
		paint();
		page.restore();
	};
	// `box` is the whole cell or merge; `clip` is the part of it on this page.
	return (page: PdfVectorPage, view: CellView, box: PixelBox, clip = box): boolean => {
		const { picture, sparkline, icon } = view;
		if (!(box.w > 0 && box.h > 0 && clip.w > 0 && clip.h > 0)) return true;
		const image = picture && pictureOf(picture.bytes);
		if (picture && image) {
			const at = cellPictureBox(picture, box);
			if (at.w > 0 && at.h > 0 && Number.isFinite(at.w + at.h))
				clipped(page, clip, () => {
					page.concat([at.w, 0, 0, -at.h, at.x, at.y + at.h]);
					page.drawImage(image);
				});
		}
		if (sparkline)
			clipped(page, clip, () => {
				page.concat([1, 0, 0, 1, box.x, box.y]);
				const shapes = sparklineShapes(sparkline, box.w, box.h);
				const svg = parseXml(`<svg xmlns="http://www.w3.org/2000/svg">${shapes}</svg>`);
				drawSvgSubtree(page, svg.documentElement, NO_IMAGES);
			});
		if (icon) {
			const key = `${icon.set}:${icon.index}`;
			let svg = icons.get(key);
			if (!svg) icons.set(key, (svg = parseXml(iconSvg(icon.set, icon.index)).documentElement));
			const drawing = svg;
			clipped(page, clip, () => {
				page.concat([1, 0, 0, 1, box.x + ICON_INSET, box.y + (box.h - ICON_SIZE) / 2]);
				drawSvgSubtree(page, drawing, NO_IMAGES);
			});
		}
		return !picture || !!image;
	};
}
