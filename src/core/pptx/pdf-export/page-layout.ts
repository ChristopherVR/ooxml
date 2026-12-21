import type { PptxData, PptxNotesMaster, PptxSlide } from '../core/types';
import { EMU_PER_PIXEL, EMU_PER_POINT } from '../../units/constants';
import { isFiniteNumber } from '../../units/finite';
import {
	HANDOUT_VERTICAL_MARGIN,
	fitSlideInFrame,
	handoutSlideFrames,
	notesPlaceholderFrame,
	type PageFrame,
} from '../core/utils/print-page-frames';
import { pathOperators, PdfVectorPage } from '../../pdf/write';

export type PptxPdfPageSize = Pick<
	PptxData,
	'width' | 'height' | 'widthEmu' | 'heightEmu' | 'notesWidthEmu' | 'notesHeightEmu' | 'notesMaster'
>;

export type PptxPdfLayout = 'slides' | 'notes' | { handouts: 1 | 2 | 3 | 4 | 6 | 9 };
export type SlideBox = PageFrame;

export const POINTS_PER_PIXEL = EMU_PER_PIXEL / EMU_PER_POINT;
export const PDF_SLIDE_MARGIN = 36;
export function slidePageSize(data: PptxPdfPageSize): [number, number] {
	return [
		data.widthEmu ? data.widthEmu / EMU_PER_POINT : data.width * POINTS_PER_PIXEL,
		data.heightEmu ? data.heightEmu / EMU_PER_POINT : data.height * POINTS_PER_PIXEL,
	];
}

/** Resolve a notes page's local frame before falling back to its master. */
export function notesPlaceholderBox(
	master: PptxNotesMaster | undefined,
	type: 'body' | 'sldimg',
	slide?: Pick<PptxSlide, 'notesShapes'>,
): SlideBox | undefined {
	const frame = notesPlaceholderFrame(master, type, slide);
	return (
		frame && {
			x: frame.x * POINTS_PER_PIXEL,
			y: frame.y * POINTS_PER_PIXEL,
			width: frame.width * POINTS_PER_PIXEL,
			height: frame.height * POINTS_PER_PIXEL,
		}
	);
}

function hasStoredPaperSize(data: PptxPdfPageSize): boolean {
	const { notesWidthEmu, notesHeightEmu } = data;
	return (
		isFiniteNumber(notesWidthEmu) &&
		notesWidthEmu > 0 &&
		isFiniteNumber(notesHeightEmu) &&
		notesHeightEmu > 0
	);
}

/** Add the seven writing rules for an occupied three-up handout slot. */
export function paintHandoutRules(
	page: PdfVectorPage,
	data: PptxPdfPageSize,
	layout: PptxPdfLayout,
	box: SlideBox,
): void {
	if (typeof layout !== 'object' || layout.handouts !== 3 || !hasStoredPaperSize(data)) return;
	const landscape = page.width > page.height;
	const x2 = landscape ? box.x + box.width : page.width - box.x;
	const x1 = x2 - box.width;
	const top = landscape ? box.y + page.height * (0.5 - HANDOUT_VERTICAL_MARGIN) : box.y;
	page.save();
	page.strokeColor(0, 0, 0);
	page.lineStyle(0.96, 0, 0);
	for (let line = 1; line <= 7; line++) {
		const y = top + (box.height * line) / 7;
		for (const op of pathOperators([
			{ t: 'M', x: x1, y },
			{ t: 'L', x: x2, y },
		]))
			page.op(op);
		page.op('S');
	}
	page.restore();
}

/** Boxes are expressed in points with the origin at the top left. */
export function createSlidePage(
	data: PptxPdfPageSize,
	layout: PptxPdfLayout,
	slide?: Pick<PptxSlide, 'notesShapes'>,
) {
	const [slideWidth, slideHeight] = slidePageSize(data);
	if (layout === 'slides')
		return {
			page: new PdfVectorPage(slideWidth, slideHeight),
			boxes: [{ x: 0, y: 0, width: slideWidth, height: slideHeight }],
		};
	const { notesWidthEmu, notesHeightEmu } = data;
	const validWidth = isFiniteNumber(notesWidthEmu) && notesWidthEmu > 0;
	const validHeight = isFiniteNumber(notesHeightEmu) && notesHeightEmu > 0;
	const width = validWidth ? notesWidthEmu / EMU_PER_POINT : 612;
	const height = validHeight ? notesHeightEmu / EMU_PER_POINT : 792;
	const page = new PdfVectorPage(width, height);
	if (layout === 'notes') {
		const frame = notesPlaceholderBox(data.notesMaster, 'sldimg', slide);
		if (frame) return { page, boxes: [fitSlideInFrame(slideWidth, slideHeight, frame)] };
	} else if (hasStoredPaperSize(data)) {
		return {
			page,
			boxes: handoutSlideFrames(page, { width: slideWidth, height: slideHeight }, layout.handouts),
		};
	}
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
