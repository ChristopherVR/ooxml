/**
 * master-view-pages.ts: the page behind View > Notes Master and View > Handout Master.
 *
 * Both masters are edited on the ordinary slide canvas, like a slide master: the binding asks
 * here for the page's size and for the slide to paint, and routes the edits through
 * `master-view.ts`. A deck without the part gets the one PowerPoint starts from.
 *
 * @module render/master-view-pages
 */
import {
	createDefaultHandoutMaster,
	createDefaultNotesMaster,
	handoutSlideFrames,
} from 'ooxml-core/pptx';
import type { HandoutSlideCount, MasterViewTab, PageFrame, PptxSlide } from 'ooxml-core/pptx';

import type { CanvasSize } from '../types';
import { DEFAULT_MASTER_PAGE_SIZE } from './master-page-layout';
import { masterViewPseudoSlide } from './master-view';
import type { MasterViewDocument, MasterViewTarget, MasterViewWrite } from './master-view';

const EMU_PER_PIXEL = 9525;
const HANDOUT_COUNTS: readonly number[] = [1, 2, 3, 4, 6, 9];
const DEFAULT_HANDOUT_COUNT = 6;

/** The sizes the master view works with, both in CSS pixels. */
export interface MasterViewSizes {
	/** The deck's slide size. */
	slide: CanvasSize;
	/** The deck's `p:notesSz`; handouts print on the same page. */
	notes?: CanvasSize | undefined;
}

/** The size of the page the selected master tab edits. */
export function masterViewPageSize(tab: MasterViewTab, sizes: MasterViewSizes): CanvasSize {
	return tab === 'slides' ? sizes.slide : (sizes.notes ?? DEFAULT_MASTER_PAGE_SIZE);
}

/**
 * The default notes or handout master for a deck that has none, as a write for the binding to
 * apply when its tab opens. Opening the view is not an edit, so the binding must not mark the
 * deck as changed; the part is written with the next save. `null` when nothing is missing.
 */
export function ensureMasterViewPart(
	document: MasterViewDocument,
	tab: MasterViewTab,
	notes: CanvasSize | undefined,
): MasterViewWrite | null {
	const page = {
		notesWidthEmu: notes && Math.round(notes.width * EMU_PER_PIXEL),
		notesHeightEmu: notes && Math.round(notes.height * EMU_PER_PIXEL),
	};
	if (tab === 'notes' && !document.notesMaster) {
		return { notesMaster: createDefaultNotesMaster(page) };
	}
	if (tab === 'handout' && !document.handoutMaster) {
		return { handoutMaster: createDefaultHandoutMaster(page) };
	}
	return null;
}

function outline(frame: PageFrame, dash: string): string {
	return `<rect x="${frame.x}" y="${frame.y}" width="${frame.width}" height="${frame.height}" fill="none" stroke="#7f7f7f" stroke-dasharray="${dash}"/>`;
}

/**
 * The outlines that show where empty placeholders and handout slides sit. They are the page's
 * background picture, so they can be neither selected nor saved.
 */
function outlinesImage(size: CanvasSize, background: string | undefined, rects: string[]): string {
	const fill = /^#[0-9a-f]{3,8}$/iu.test(background ?? '') ? background : '#ffffff';
	const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${size.width}" height="${size.height}" viewBox="0 0 ${size.width} ${size.height}"><rect width="100%" height="100%" fill="${fill}"/>${rects.join('')}</svg>`;
	return `data:image/svg+xml,${encodeURIComponent(svg)}`;
}

/** The slide the canvas paints for the master view, whichever tab is open. */
export function masterViewPageSlide(
	document: MasterViewDocument,
	target: MasterViewTarget | null | undefined,
	sizes: MasterViewSizes,
	handoutSlidesPerPage?: number,
): PptxSlide | undefined {
	const slide = masterViewPseudoSlide(document, target);
	if (!slide || !target || target.tab === 'slides' || slide.backgroundImage) {
		return slide;
	}
	const size = masterViewPageSize(target.tab, sizes);
	const rects = slide.elements
		.filter((element) => element.placeholderType)
		.map((element) => outline(element, '4 3'));
	if (target.tab === 'handout') {
		const count = document.handoutMaster?.slidesPerPage ?? handoutSlidesPerPage;
		const slots = HANDOUT_COUNTS.includes(count ?? 0) ? count : DEFAULT_HANDOUT_COUNT;
		rects.push(
			...handoutSlideFrames(size, sizes.slide, slots as HandoutSlideCount).map((frame) =>
				outline(frame, '1 3'),
			),
		);
	}
	return { ...slide, backgroundImage: outlinesImage(size, slide.backgroundColor, rects) };
}
