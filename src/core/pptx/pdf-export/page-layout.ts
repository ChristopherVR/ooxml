import type { PptxData } from '../core/types';
import { PdfVectorPage } from '../../pdf/write';

export type PptxPdfPageSize = Pick<
	PptxData,
	'width' | 'height' | 'widthEmu' | 'heightEmu' | 'notesWidthEmu' | 'notesHeightEmu'
>;

export type PptxPdfLayout = 'slides' | 'notes' | { handouts: 1 | 2 | 3 | 4 | 6 | 9 };
export interface SlideBox {
	x: number;
	y: number;
	width: number;
	height: number;
}

const POINTS_PER_PIXEL = 72 / 96;
const EMU_PER_POINT = 12700;
export const PDF_SLIDE_MARGIN = 36;

export function slidePageSize(data: PptxPdfPageSize): [number, number] {
	return [
		data.widthEmu ? data.widthEmu / EMU_PER_POINT : data.width * POINTS_PER_PIXEL,
		data.heightEmu ? data.heightEmu / EMU_PER_POINT : data.height * POINTS_PER_PIXEL,
	];
}

/** Boxes are expressed in points with the origin at the top left. */
export function createSlidePage(data: PptxPdfPageSize, layout: PptxPdfLayout) {
	const [slideWidth, slideHeight] = slidePageSize(data);
	if (layout === 'slides')
		return {
			page: new PdfVectorPage(slideWidth, slideHeight),
			boxes: [{ x: 0, y: 0, width: slideWidth, height: slideHeight }],
		};
	const width = layout === 'notes' && data.notesWidthEmu ? data.notesWidthEmu / EMU_PER_POINT : 612;
	const height =
		layout === 'notes' && data.notesHeightEmu ? data.notesHeightEmu / EMU_PER_POINT : 792;
	const page = new PdfVectorPage(width, height);
	const count = layout === 'notes' ? 1 : layout.handouts;
	const columns = count === 9 ? 3 : count === 4 || count === 6 ? 2 : 1;
	const rows = Math.ceil(count / columns);
	const margin = Math.min(PDF_SLIDE_MARGIN, width / 8, height / 8);
	const cellWidth = (width - 2 * margin) / columns;
	const cellHeight = ((height - 2 * margin) * (layout === 'notes' ? 0.6 : 1)) / rows;
	const scale = Math.min((cellWidth - 12) / slideWidth, (cellHeight - 12) / slideHeight);
	const drawWidth = slideWidth * scale;
	const drawHeight = slideHeight * scale;
	const boxes: SlideBox[] = [];
	for (let slot = 0; slot < count; slot++) {
		const left = margin + (slot % columns) * cellWidth;
		boxes.push({
			x: left + (cellWidth - drawWidth) / 2,
			y: margin + Math.floor(slot / columns) * cellHeight + (cellHeight - drawHeight) / 2,
			width: drawWidth,
			height: drawHeight,
		});
	}
	return { page, boxes };
}
