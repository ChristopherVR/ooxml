import {
	buildVectorPdf,
	pdfALevel,
	renderPdfSlideScene,
	type PdfDestination,
} from '../../pdf/write';
import type { PdfSceneReport, PdfSlideScene, PdfVectorPage } from 'ooxml-core/pdf/write';
import type { PptxSlide } from '../core/types';
import { deriveSlideTitle } from '../core/utils/slide-title';
import {
	createSlidePage,
	type PptxPdfLayout,
	type PptxPdfPageSize,
	type SlideBox,
} from './page-layout';
import { selectPptxPdfSlides } from './selection';

type PdfSlideMetadata = Partial<Pick<PptxSlide, 'elements' | 'hidden' | 'name'>>;

interface PptxPdfPagesOptions {
	data: PptxPdfPageSize & { slides: readonly PdfSlideMetadata[] };
	indexes: readonly number[];
	layout?: PptxPdfLayout;
	title?: string;
	date?: Date;
	pdfA?: boolean;
	signal?: AbortSignal;
	onProgress?: (done: number, total: number) => void;
	/** Prepare slide content in slide coordinates. Missing captures can be skipped. */
	prepareSlide: (index: number) => Promise<PdfSlideScene | undefined>;
	onSlideRendered?: (index: number, report: PdfSceneReport) => void;
	paintNotes?: (page: PdfVectorPage, box: SlideBox, index: number) => PdfVectorPage[];
}

function checkAbort(signal: AbortSignal | undefined): void {
	if (signal?.aborted) throw new DOMException('Export cancelled', 'AbortError');
}

export function validatePptxPdfPageSize(data: PptxPdfPageSize): void {
	if (!(data.width > 0 && data.height > 0) || !Number.isFinite(data.width + data.height))
		throw new RangeError('The presentation has invalid slide dimensions.');
}

export function validatePptxPdfLayout(layout: PptxPdfLayout): void {
	if (typeof layout === 'object' && ![1, 2, 3, 4, 6, 9].includes(layout.handouts))
		throw new RangeError('Unsupported PowerPoint handout layout.');
}

/** Assemble PowerPoint PDF pages from a model or a host's slide capture. */
export async function writePptxPdfPages(options: PptxPdfPagesOptions) {
	const { data, signal, onProgress } = options;
	const indexes = selectPptxPdfSlides(data.slides, options.indexes, true);
	const layout = options.layout ?? 'slides';
	validatePptxPdfLayout(layout);
	validatePptxPdfPageSize(data);
	checkAbort(signal);
	const pages: PdfVectorPage[] = [];
	const rendered = new Map<
		number,
		{ destination: PdfDestination; box: SlideBox; slide: PdfSlideMetadata | undefined }
	>();
	const slots = typeof layout === 'object' ? layout.handouts : 1;
	for (let start = 0; start < indexes.length; start += slots) {
		const { page, boxes } = createSlidePage(data, layout);
		page.concat([1, 0, 0, -1, 0, page.height]);
		let painted = false;
		for (const [slot, box] of boxes.entries()) {
			const index = indexes[start + slot];
			if (index === undefined) break;
			checkAbort(signal);
			onProgress?.(start + slot, indexes.length);
			checkAbort(signal);
			const scene = await options.prepareSlide(index);
			checkAbort(signal);
			if (!scene) continue;
			if (!painted) {
				pages.push(page);
				painted = true;
			}
			page.save();
			page.rect(box.x, box.y, box.width, box.height);
			page.op('W n');
			page.concat([box.width / data.width, 0, 0, box.height / data.height, box.x, box.y]);
			const report = renderPdfSlideScene(page, scene);
			page.restore();
			options.onSlideRendered?.(index, report);
			rendered.set(index, {
				destination: { page, x: box.x, y: page.height - box.y },
				box,
				slide: data.slides[index],
			});
			if (layout === 'notes' && options.paintNotes) {
				for (const sheet of options.paintNotes(page, box, index)) pages.push(sheet);
			}
		}
	}
	if (!pages.length) throw new Error('There are no slides to export.');
	onProgress?.(indexes.length, indexes.length);
	checkAbort(signal);
	for (const {
		slide,
		destination: { page },
		box,
	} of rendered.values()) {
		for (const shape of slide?.elements ?? []) {
			const action = shape.actionClick;
			if (shape.hidden || !action) continue;
			const dest =
				action.targetSlideIndex === undefined
					? undefined
					: rendered.get(action.targetSlideIndex)?.destination;
			const uri =
				action.url && /^(?:https?:|mailto:|tel:)/i.test(action.url) ? action.url : undefined;
			const target = dest ? { dest } : uri ? { uri } : undefined;
			if (!target) continue;
			const x = box.x + (shape.x * box.width) / data.width;
			const y = page.height - box.y - (shape.y * box.height) / data.height;
			const right = x + (shape.width * box.width) / data.width;
			const bottom = y - (shape.height * box.height) / data.height;
			if (!Number.isFinite(x + y + right + bottom) || right <= x || y <= bottom) continue;
			page.annotate({
				kind: 'link',
				rect: [x, bottom, right, y],
				...target,
			});
		}
	}
	const outline = [...rendered].map(([index, { slide, destination }]) => ({
		title:
			(slide?.elements && deriveSlideTitle({ elements: slide.elements })) ||
			slide?.name?.trim() ||
			`Slide ${index + 1}`,
		dest: destination,
	}));
	const level = pdfALevel(pages);
	const bytes = buildVectorPdf(pages, {
		outline,
		...(options.title && { title: options.title }),
		...(options.date && { date: options.date }),
		...(options.pdfA && { pdfA: true, pdfALevel: level }),
	});
	return { bytes, pages, level };
}
