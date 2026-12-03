import { sutherlandHodgman } from '../../geometry/shape-boolean-clipping';
import type { PdfImageResource, PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { DrawingTransform } from '../drawing-arrange';
import type { LayoutObject } from '../layout/input';
import { inWordPdfPagePoints, wordPdfPt } from './pdf-units';

const pt = 0.75;
// Word's native clip for a rotated picture with no effect extent extends 12 pt below its slot.
const INLINE_CLIP_ROOM_PT = 12;
const pdfNumber = (value: number) => (Math.abs(value) < 1e-8 ? 0 : Number(value.toPrecision(5)));

/** Paint Word's inline bitmap matrix and clip in page point coordinates. */
export function paintTransformedInlinePicture(
	page: PdfVectorPage,
	resource: PdfImageResource,
	transform: DrawingTransform,
	box: {
		x: number;
		y: number;
		width: number;
		height: number;
		bitmapWidth: number;
		bitmapHeight: number;
		pageHeightPx: number;
		frame: LayoutObject['inlinePictureFrame'];
	},
): void {
	const { x, y, width, height, bitmapWidth, bitmapHeight, pageHeightPx, frame } = box;
	const angle = ((transform.rotation ?? 0) * Math.PI) / 180;
	const w = bitmapWidth * pt;
	const h = bitmapHeight * pt;
	// A sideways slot changes the origin by half the difference between the whole-twip extents.
	const delta = frame?.sideways
		? (Math.floor(width * 15 + 1e-9) - Math.floor(height * 15 + 1e-9)) / 40
		: 0;
	const cx = x * pt + w / 2 - delta;
	const cy = page.height - y * pt - h / 2 - delta;
	const a = w * Math.cos(angle) * (transform.flipH ? -1 : 1);
	const b = -w * Math.sin(angle) * (transform.flipH ? -1 : 1);
	const c = h * Math.sin(angle) * (transform.flipV ? -1 : 1);
	const d = h * Math.cos(angle) * (transform.flipV ? -1 : 1);
	const e = cx - (a + c) / 2;
	const f = cy - (b + d) / 2;
	const quad = [
		{ x: e, y: f },
		{ x: e + a, y: f + b },
		{ x: e + a + c, y: f + b + d },
		{ x: e + c, y: f + d },
	];
	if (a * d - b * c < 0) quad.reverse();
	const top = page.height - wordPdfPt((y - (frame?.top ?? 0)) * pt);
	const slotHeight = (frame?.sideways ? width : height) + (frame?.top ?? 0) + (frame?.bottom ?? 0);
	const bottom = top - wordPdfPt(slotHeight * pt) - INLINE_CLIP_ROOM_PT;
	const clip = frame
		? sutherlandHodgman(quad, [
				{ x: 0, y: bottom },
				{ x: page.width, y: bottom },
				{ x: page.width, y: top },
				{ x: 0, y: top },
			])
		: quad;
	if (!clip.length) return;
	inWordPdfPagePoints(page, pageHeightPx, () => {
		page.op(
			clip
				.map(({ x, y }, index) => `${pdfNumber(x)} ${pdfNumber(y)} ${index ? 'l' : 'm'}`)
				.join(' ') + ' h W* n',
		);
		page.concat([a, b, c, d, e, f].map(pdfNumber));
		page.drawImage(resource);
	});
}
