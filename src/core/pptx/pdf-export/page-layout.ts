import type { PptxData, PptxNotesMaster } from '../core/types';
import { EMU_PER_PIXEL, EMU_PER_POINT } from '../../units/constants';
import { isFiniteNumber } from '../../units/finite';
import { pathOperators, PdfVectorPage } from '../../pdf/write';

export type PptxPdfPageSize = Pick<
	PptxData,
	'width' | 'height' | 'widthEmu' | 'heightEmu' | 'notesWidthEmu' | 'notesHeightEmu' | 'notesMaster'
>;

export type PptxPdfLayout = 'slides' | 'notes' | { handouts: 1 | 2 | 3 | 4 | 6 | 9 };
export interface SlideBox {
	x: number;
	y: number;
	width: number;
	height: number;
}

export const POINTS_PER_PIXEL = EMU_PER_PIXEL / EMU_PER_POINT;
export const PDF_SLIDE_MARGIN = 36;

export function slidePageSize(data: PptxPdfPageSize): [number, number] {
	return [
		data.widthEmu ? data.widthEmu / EMU_PER_POINT : data.width * POINTS_PER_PIXEL,
		data.heightEmu ? data.heightEmu / EMU_PER_POINT : data.height * POINTS_PER_PIXEL,
	];
}

function fitSlide(width: number, height: number, frame: SlideBox): SlideBox {
	const scale = Math.min(frame.width / width, frame.height / height);
	const drawWidth = width * scale;
	const drawHeight = height * scale;
	return {
		x: frame.x + (frame.width - drawWidth) / 2,
		y: frame.y + (frame.height - drawHeight) / 2,
		width: drawWidth,
		height: drawHeight,
	};
}

function placeholderBox(frame: Partial<SlideBox> | undefined): SlideBox | undefined {
	if (!frame) return undefined;
	const { x, y, width, height } = frame;
	if (
		!isFiniteNumber(x) ||
		!isFiniteNumber(y) ||
		!isFiniteNumber(width) ||
		!isFiniteNumber(height) ||
		width <= 0 ||
		height <= 0
	) {
		return undefined;
	}
	return {
		x: x * POINTS_PER_PIXEL,
		y: y * POINTS_PER_PIXEL,
		width: width * POINTS_PER_PIXEL,
		height: height * POINTS_PER_PIXEL,
	};
}

/** The authored notes placeholder in print-page coordinates. */
export function notesMasterBox(
	master: PptxNotesMaster | undefined,
	type: 'body' | 'sldimg',
): SlideBox | undefined {
	const frame = master?.placeholders?.find((ph) => ph.type.toLowerCase() === type);
	const element = master?.elements?.find((ph) => ph.placeholderType?.toLowerCase() === type);
	return placeholderBox(frame) ?? placeholderBox(element);
}

function hasPortraitHandoutGrid(data: PptxPdfPageSize): boolean {
	const { notesWidthEmu, notesHeightEmu } = data;
	return (
		isFiniteNumber(notesWidthEmu) &&
		notesWidthEmu > 0 &&
		isFiniteNumber(notesHeightEmu) &&
		notesHeightEmu >= notesWidthEmu
	);
}

/** Add the seven writing rules beside an occupied, three-up portrait handout slot. */
export function paintHandoutRules(
	page: PdfVectorPage,
	data: PptxPdfPageSize,
	layout: PptxPdfLayout,
	box: SlideBox,
): void {
	if (typeof layout !== 'object' || layout.handouts !== 3 || !hasPortraitHandoutGrid(data)) return;
	const x2 = page.width - box.x;
	const x1 = x2 - box.width;
	page.save();
	page.strokeColor(0, 0, 0);
	page.lineStyle(0.96, 0, 0);
	for (let line = 1; line <= 7; line++) {
		const y = box.y + (box.height * line) / 7;
		for (const op of pathOperators([
			{ t: 'M', x: x1, y },
			{ t: 'L', x: x2, y },
		]))
			page.op(op);
		page.op('S');
	}
	page.restore();
}

/** Margins and ordering measured in PowerPoint's portrait handout PDF output. */
function portraitHandoutBoxes(
	page: PdfVectorPage,
	slideWidth: number,
	slideHeight: number,
	count: Extract<PptxPdfLayout, object>['handouts'],
): SlideBox[] {
	const columns = count <= 2 ? 1 : count === 9 ? 3 : 2;
	const rows = count === 3 ? 3 : count / columns;
	const left = 0.07 * page.width;
	const top = 0.065 * page.height;
	const columnGap = 0.04 * page.width;
	const cellWidth = (page.width - 2 * left - (columns - 1) * columnGap) / columns;
	const cellHeight = (page.height - 2 * top) / rows;
	return Array.from({ length: count }, (_, slot) =>
		fitSlide(slideWidth, slideHeight, {
			x: left + Math.floor(slot / rows) * (cellWidth + columnGap),
			y: top + (slot % rows) * cellHeight,
			width: cellWidth,
			height: cellHeight,
		}),
	);
}

/** Boxes are expressed in points with the origin at the top left. */
export function createSlidePage(data: PptxPdfPageSize, layout: PptxPdfLayout) {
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
		const frame = notesMasterBox(data.notesMaster, 'sldimg');
		if (frame) return { page, boxes: [fitSlide(slideWidth, slideHeight, frame)] };
	} else if (hasPortraitHandoutGrid(data)) {
		return { page, boxes: portraitHandoutBoxes(page, slideWidth, slideHeight, layout.handouts) };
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
