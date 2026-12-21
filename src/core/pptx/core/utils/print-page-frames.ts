/**
 * Where slides, notes and handout miniatures sit on a printed page, in whatever unit the caller
 * measures the page in. The notes and handout PDF, the Notes Page view and the Handout Master
 * view all lay out through here.
 *
 * @module utils/print-page-frames
 */
import { isFiniteNumber } from '../../../units/finite';
import type { PptxNotesMaster, PptxSlide } from '../types';

export interface PageFrame {
	x: number;
	y: number;
	width: number;
	height: number;
}

export type HandoutSlideCount = 1 | 2 | 3 | 4 | 6 | 9;

/** Vertical margin of a handout page as a fraction of its height. */
export const HANDOUT_VERTICAL_MARGIN = 0.065;
const PORTRAIT_HANDOUT_COLUMNS = { 1: 1, 2: 1, 3: 2, 4: 2, 6: 2, 9: 3 };
const LANDSCAPE_HANDOUT_COLUMNS = { 1: 1, 2: 2, 3: 3, 4: 2, 6: 3, 9: 3 };

/** The largest box with the slide's proportions centred in `frame`. */
export function fitSlideInFrame(width: number, height: number, frame: PageFrame): PageFrame {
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

/** Margins and ordering measured in PowerPoint's handout PDF output. */
export function handoutSlideFrames(
	page: { width: number; height: number },
	slide: { width: number; height: number },
	count: HandoutSlideCount,
): PageFrame[] {
	const landscape = page.width > page.height;
	const columns = (landscape ? LANDSCAPE_HANDOUT_COLUMNS : PORTRAIT_HANDOUT_COLUMNS)[count];
	// Three-up reserves a landscape row or a portrait column for writing rules.
	const rows = count === 3 ? (landscape ? 2 : 3) : count / columns;
	const left = 0.07 * page.width;
	const top = HANDOUT_VERTICAL_MARGIN * page.height;
	const columnGap = 0.04 * page.width;
	const cellWidth = (page.width - 2 * left - (columns - 1) * columnGap) / columns;
	const cellHeight = (page.height - 2 * top) / rows;
	return Array.from({ length: count }, (_, slot) =>
		fitSlideInFrame(slide.width, slide.height, {
			x: left + (landscape ? slot % columns : Math.floor(slot / rows)) * (cellWidth + columnGap),
			y: top + (landscape ? Math.floor(slot / columns) : slot % rows) * cellHeight,
			width: cellWidth,
			height: cellHeight,
		}),
	);
}

function usableFrame(frame: Partial<PageFrame> | undefined): PageFrame | undefined {
	if (!frame) return undefined;
	const { x, y, width, height } = frame;
	return isFiniteNumber(x) &&
		isFiniteNumber(y) &&
		isFiniteNumber(width) &&
		isFiniteNumber(height) &&
		width > 0 &&
		height > 0
		? { x, y, width, height }
		: undefined;
}

/**
 * A notes page placeholder's frame in CSS pixels: the page's own frame first, then its master's.
 */
export function notesPlaceholderFrame(
	master: PptxNotesMaster | undefined,
	type: 'body' | 'sldimg',
	slide?: Pick<PptxSlide, 'notesShapes'>,
): PageFrame | undefined {
	const local = slide?.notesShapes?.find((ph) => ph.placeholderType?.toLowerCase() === type);
	const element = usableFrame(
		master?.elements?.find((ph) => ph.placeholderType?.toLowerCase() === type),
	);
	const loaded = usableFrame(master?.placeholders?.find((ph) => ph.type.toLowerCase() === type));
	// The master's element moves when it is edited; its loaded frame keeps the fractional pixels.
	const unmoved =
		loaded &&
		element &&
		(['x', 'y', 'width', 'height'] as const).every(
			(key) => Math.abs(loaded[key] - element[key]) <= 0.5,
		);
	return usableFrame(local) ?? (unmoved ? loaded : (element ?? loaded));
}
