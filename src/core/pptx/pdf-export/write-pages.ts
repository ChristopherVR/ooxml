import { buildVectorPdf, pdfALevel, renderPdfSlideScene } from '../../pdf/write';
import type {
	PdfDestination,
	PdfOutlineItem,
	PdfSceneReport,
	PdfSlideScene,
	PdfStructElement,
	PdfVectorPage,
} from 'ooxml-core/pdf/write';
import { isOpenableHyperlinkHref } from '../../opc';
import type { PdfTextLink } from '../../pdf/write/pdf-text-links';
import type { PptxCoreProperties, PptxElement, PptxSlide } from '../core/types';
import { deriveSlideTitle } from '../core/utils/slide-title';
import { visibleElementText } from '../editor/render/slide-search';
import {
	createSlidePage,
	paintHandoutRules,
	type PptxPdfLayout,
	type PptxPdfPageSize,
	type SlideBox,
} from './page-layout';
import { withDirectedText } from './scene-text';
import { selectPptxPdfSlides } from './selection';

type PdfSlideMetadata = Partial<Pick<PptxSlide, 'elements' | 'hidden' | 'name' | 'notesShapes'>>;

interface PptxPdfPagesOptions {
	data: PptxPdfPageSize & { slides: readonly PdfSlideMetadata[] };
	indexes: readonly number[];
	/** A custom show can visit the same deck slide more than once. */
	preserveRepeatedSlides?: boolean;
	layout?: PptxPdfLayout;
	title?: string;
	properties?: PptxCoreProperties;
	tagged?: boolean;
	date?: Date;
	pdfA?: boolean;
	signal?: AbortSignal;
	onProgress?: (done: number, total: number) => void;
	/** Prepare slide content in slide coordinates. Missing captures can be skipped. */
	prepareSlide: (index: number) => Promise<PdfSlideScene | undefined>;
	onSlideRendered?: (index: number, report: PdfSceneReport) => void;
	paintPrintFields?: (page: PdfVectorPage, index: number, sheetNumber: number) => Promise<void>;
	paintNotes?: (
		page: PdfVectorPage,
		box: SlideBox,
		index: number,
		section?: PdfStructElement,
	) => PdfVectorPage[] | Promise<PdfVectorPage[]>;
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
	const indexes = selectPptxPdfSlides(
		data.slides,
		options.indexes,
		true,
		options.preserveRepeatedSlides,
	);
	const layout = options.layout ?? 'slides';
	validatePptxPdfLayout(layout);
	validatePptxPdfPageSize(data);
	checkAbort(signal);
	const pages: PdfVectorPage[] = [];
	const structure: PdfStructElement | undefined = options.tagged
		? { type: 'Document', kids: [] }
		: undefined;
	const destinations = new Map<number, PdfDestination>();
	const rendered: Array<{
		index: number;
		destination: PdfDestination;
		box: SlideBox;
		slide: PdfSlideMetadata | undefined;
		links: readonly PdfTextLink[];
	}> = [];
	const slots = typeof layout === 'object' ? layout.handouts : 1;
	for (let start = 0; start < indexes.length; start += slots) {
		const { page, boxes } = createSlidePage(data, layout, data.slides[indexes[start]!]);
		page.concat([1, 0, 0, -1, 0, page.height]);
		let painted = false;
		for (const [slot, box] of boxes.entries()) {
			const index = indexes[start + slot];
			if (index === undefined) break;
			checkAbort(signal);
			onProgress?.(start + slot, indexes.length);
			checkAbort(signal);
			const prepared = await options.prepareSlide(index);
			const scene = prepared && (await withDirectedText(prepared));
			checkAbort(signal);
			if (!scene) continue;
			if (!painted) {
				pages.push(page);
				painted = true;
				if (structure) page.beginArtifact('Pagination');
				await options.paintPrintFields?.(page, index, pages.length);
				if (structure) page.endMarked();
			}
			const section: PdfStructElement | undefined = structure
				? { type: 'Sect', kids: [] }
				: undefined;
			if (section && structure) {
				const slide = data.slides[index];
				const alt =
					slide?.elements
						?.map((element) => visibleElementText(element, true))
						.filter(Boolean)
						.join('\n') ||
					slide?.name ||
					`Slide ${index + 1}`;
				section.kids.push({
					type: 'Figure',
					alt,
					kids: [{ page, mcid: page.beginMarked('Figure') }],
				});
				structure.kids.push(section);
			}
			page.save();
			page.rect(box.x, box.y, box.width, box.height);
			page.op('W n');
			const { result: report, links } = page.captureTextLinks(() => {
				page.concat([box.width / data.width, 0, 0, box.height / data.height, box.x, box.y]);
				return renderPdfSlideScene(page, scene);
			});
			page.restore();
			paintHandoutRules(page, data, layout, box);
			if (section) page.endMarked();
			options.onSlideRendered?.(index, report);
			const destination = { page, x: box.x, y: page.height - box.y };
			if (!destinations.has(index)) destinations.set(index, destination);
			rendered.push({ index, destination, box, slide: data.slides[index], links });
			if (layout === 'notes' && options.paintNotes) {
				for (const sheet of await options.paintNotes(page, box, index, section)) {
					pages.push(sheet);
					if (structure) sheet.beginArtifact('Pagination');
					await options.paintPrintFields?.(sheet, index, pages.length);
					if (structure) sheet.endMarked();
				}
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
		links,
	} of rendered) {
		for (const {
			url,
			rect: [x1, y1, x2, y2],
			quad,
		} of links) {
			const slide = /^ppaction:\/\/hlinksldjump\?slideIndex=(\d+)$/i.exec(url)?.[1];
			const dest = slide === undefined ? undefined : destinations.get(Number(slide));
			const uri = isOpenableHyperlinkHref(url, {
				additionalOpenSchemes: ['tel'],
				openRelative: false,
			})
				? url.trim()
				: undefined;
			const target = dest ? { dest } : uri ? { uri } : undefined;
			if (!target) continue;
			const left = Math.max(box.x, x1);
			const top = Math.max(box.y, y1);
			const right = Math.min(box.x + box.width, x2);
			const bottom = Math.min(box.y + box.height, y2);
			if (!Number.isFinite(left + top + right + bottom) || right <= left || bottom <= top) continue;
			// PDF viewers require all quadrilateral vertices to be inside the annotation rectangle.
			const quadPoints =
				quad && left === x1 && top === y1 && right === x2 && bottom === y2
					? ([
							quad[0],
							page.height - quad[1],
							quad[2],
							page.height - quad[3],
							quad[4],
							page.height - quad[5],
							quad[6],
							page.height - quad[7],
						] as const)
					: undefined;
			page.annotate({
				kind: 'link',
				rect: [left, page.height - bottom, right, page.height - top],
				...(quadPoints && { quadPoints }),
				...target,
			});
		}
		const annotateActions = (elements: readonly PptxElement[], ox: number, oy: number) => {
			for (const shape of elements) {
				if (shape.hidden) continue;
				const sx = ox + shape.x;
				const sy = oy + shape.y;
				const action = shape.actionClick;
				if (action) {
					const dest =
						action.targetSlideIndex === undefined
							? undefined
							: destinations.get(action.targetSlideIndex);
					const uri =
						action.url && /^(?:https?:|mailto:|tel:)/i.test(action.url) ? action.url : undefined;
					const target = dest ? { dest } : uri ? { uri } : undefined;
					if (target) {
						const x = box.x + (sx * box.width) / data.width;
						const y = page.height - box.y - (sy * box.height) / data.height;
						const right = x + (shape.width * box.width) / data.width;
						const bottom = y - (shape.height * box.height) / data.height;
						if (Number.isFinite(x + y + right + bottom) && right > x && y > bottom) {
							page.annotate({
								kind: 'link',
								rect: [x, bottom, right, y],
								...target,
							});
						}
					}
				}
				if (shape.type === 'group' && shape.children.length) {
					annotateActions(shape.children, sx, sy);
				}
			}
		};
		annotateActions(slide?.elements ?? [], 0, 0);
	}
	const outline = rendered.map(({ index, slide, destination }) => ({
		title:
			(slide?.elements &&
				deriveSlideTitle({ elements: slide.elements.filter((element) => !element.hidden) })) ||
			slide?.name?.trim() ||
			`Slide ${index + 1}`,
		dest: destination,
	}));
	return finishPresentationPdf(pages, outline, options, structure);
}

export function finishPresentationPdf(
	pages: PdfVectorPage[],
	outline: PdfOutlineItem[],
	options: Pick<PptxPdfPagesOptions, 'properties' | 'title' | 'pdfA' | 'date'>,
	structure?: PdfStructElement,
) {
	const level = pdfALevel(pages);
	const { creator, subject, keywords } = options.properties ?? {};
	const title = options.properties?.title || options.title;
	const bytes = buildVectorPdf(pages, {
		outline,
		...(creator && { author: creator }),
		...(subject && { subject }),
		...(keywords && { keywords }),
		...(structure && { structure }),
		...(title && { title }),
		...(options.date && { date: options.date }),
		...(options.pdfA && { pdfA: true, pdfALevel: level }),
	});
	return { bytes, pages, level };
}
