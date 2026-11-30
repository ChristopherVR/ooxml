import {
	buildVectorPdf,
	collectSvgImages,
	descendantElements,
	drawSvgLayers,
	parseSvgMarkup,
	pdfALevel,
	pdfDataPictureResource,
	PdfVectorPage,
	staticPdfFonts,
	staticPdfText,
	wrapPdfText,
	type PdfDestination,
	type PdfImageResource,
	type StaticPdfFontOptions,
} from '../../pdf/write';
import { SvgExporter } from '../converter';
import type { PptxData, PptxElement, PptxSlide } from '../core/types';
import { buildFieldSubstitutionContext, resolveSlideTitle } from '../core/utils/field-context';
import { flattenElementsDeep } from '../core/utils/flatten-elements';
import { substituteFieldText } from '../core/utils/text-field-substitution';
import { presentationPictures, type PptxPdfImageLoader } from './pictures';
import {
	createSlidePage,
	PDF_SLIDE_MARGIN,
	type PptxPdfLayout,
	type SlideBox,
} from './page-layout';

export type { PptxPdfLayout } from './page-layout';
export type { PptxPdfImageLoader } from './pictures';

export interface PptxPdfOptions extends StaticPdfFontOptions {
	/** Slide indices, zero-based. Ranges are inclusive. */
	slides?: 'all' | { from: number; to: number } | readonly number[];
	includeHidden?: boolean;
	layout?: PptxPdfLayout;
	/** Load an embedded raster part on a selected slide, for example `handler.getMediaArrayBuffer`. */
	loadImage?: PptxPdfImageLoader;
	now?: Date;
}

export interface PptxPdfReport {
	pages: number;
	embeddedFonts: string[];
	substitutedFonts: string[];
	omitted: { kind: string; reason: string; slides: number[] }[];
	notes: string[];
	pdfA?: { part: 2; level: 'B' | 'U'; conformant: boolean };
}

const isIndex = (index: number, length: number) =>
	Number.isInteger(index) && index >= 0 && index < length;

function selectedSlides(data: PptxData, options: PptxPdfOptions) {
	const selection = options.slides ?? 'all';
	const length = data.slides.length;
	const indices = data.slides.map((_, index) => index);
	if (selection === 'all')
		return indices.filter((index) => options.includeHidden || !data.slides[index]?.hidden);
	if ('from' in selection) {
		if (
			!isIndex(selection.from, length) ||
			!isIndex(selection.to, length) ||
			selection.to < selection.from
		)
			throw new RangeError('The slide range is outside the presentation.');
		return indices
			.slice(selection.from, selection.to + 1)
			.filter((index) => options.includeHidden || !data.slides[index]?.hidden);
	}
	if (selection.some((index) => !isIndex(index, length)))
		throw new RangeError('A slide index is outside the presentation.');
	return [...new Set(selection)].filter(
		(index) => options.includeHidden || !data.slides[index]?.hidden,
	);
}

/** Writes selectable text and vector slides, notes or handouts without a browser. */
export async function exportPptxPdf(data: PptxData, options: PptxPdfOptions = {}) {
	const layout = options.layout ?? 'slides';
	if (typeof layout === 'object' && ![1, 2, 3, 4, 6, 9].includes(layout.handouts))
		throw new RangeError('Unsupported PowerPoint handout layout.');
	if (!(data.width > 0 && data.height > 0) || !Number.isFinite(data.width + data.height))
		throw new RangeError('The presentation has invalid slide dimensions.');
	const selected = selectedSlides(data, options);
	if (!selected.length) throw new RangeError('The selection contains no visible slides.');
	const hasElement = (matches: (element: PptxElement) => boolean) =>
		selected.some((index) =>
			flattenElementsDeep(data.slides[index]!.elements).some(
				(element) => !element.hidden && matches(element),
			),
		);
	const [chartPainter, tableStyler] = await Promise.all([
		hasElement((element) => element.type === 'chart' && element.chartData?.chartType === 'bar')
			? import('./charts')
			: undefined,
		hasElement((element) => element.type === 'table' && !!element.tableData?.tableStyleId)
			? import('./table-style')
			: undefined,
	]);
	const fonts = staticPdfFonts(options);
	const pages: PdfVectorPage[] = [];
	const notes = new Set<string>();
	const omitted = new Map<string, PptxPdfReport['omitted'][number]>();
	const destinations = new Map<number, PdfDestination>();
	const links: { slide: PptxSlide; page: PdfVectorPage; box: SlideBox }[] = [];
	const images = new Map<string, PdfImageResource>();
	const preparePictures = options.loadImage && presentationPictures(options.loadImage, images);
	const now = options.now ?? new Date();
	const reportOmitted = (kind: string, reason: string, index: number) => {
		const key = `${kind}\u0000${reason}`;
		const entry = omitted.get(key) ?? { kind, reason, slides: [] };
		if (!entry.slides.includes(index + 1)) entry.slides.push(index + 1);
		omitted.set(key, entry);
	};
	const slots = typeof layout === 'object' ? layout.handouts : 1;
	for (let start = 0; start < selected.length; start += slots) {
		const { page, boxes } = createSlidePage(data, layout);
		pages.push(page);
		page.concat([1, 0, 0, -1, 0, page.height]);
		for (let slot = 0; slot < slots && start + slot < selected.length; slot++) {
			const index = selected[start + slot]!;
			const slide = data.slides[index]!;
			const box = boxes[slot]!;
			const fields = buildFieldSubstitutionContext({
				slide,
				headerFooter: data.headerFooter,
				customProperties: data.customProperties,
				firstSlideNumber: data.firstSlideNumber,
				now,
			});
			destinations.set(index, { page, x: box.x, y: page.height - box.y });
			const prepared = preparePictures ? await preparePictures(slide) : slide;
			const styled = tableStyler?.withPdfTableStyles(prepared, data, (message) =>
				notes.add(message),
			);
			const svg = await parseSvgMarkup(
				SvgExporter.exportSlide(styled ?? prepared, data.width, data.height, {
					...(data.theme?.fontScheme?.minorFont?.latin && {
						defaultFontFamily: data.theme.fontScheme.minorFont.latin,
					}),
					measureText: (text, style) => staticPdfText(text, style, fonts).width,
					physicalTextSize: true,
					fieldText: (segment) =>
						substituteFieldText(segment.text, segment.fieldType, fields, segment.style.language),
					...(chartPainter && {
						chartSvg: (element) => {
							const markup = chartPainter.renderPdfChart(element, data.theme);
							if (markup) notes.add('Chart layout and formatting can differ from PowerPoint.');
							return markup;
						},
					}),
					onPlaceholder: (kind) => reportOmitted(kind, 'Only a placeholder was available.', index),
				}),
			);
			if (!svg) {
				reportOmitted('slide', 'The slide SVG could not be read.', index);
				continue;
			}
			if (slide.backgroundGradient || slide.backgroundPattern)
				notes.add('Some slide background fills use the flat fallback from the SVG renderer.');
			for (const child of descendantElements(svg)) {
				if (child.getAttribute('data-pptx-element') === 'chart')
					notes.add('Charts use the static renderer’s simplified plot and axes.');
			}
			for (const href of collectSvgImages(svg)) {
				if (images.has(href)) continue;
				const resource = pdfDataPictureResource(href);
				if (resource) images.set(href, resource);
			}
			page.save();
			page.rect(box.x, box.y, box.width, box.height);
			page.op('W n');
			page.concat([box.width / data.width, 0, 0, box.height / data.height, box.x, box.y]);
			const result = drawSvgLayers(page, svg, images, fonts);
			page.restore();
			for (const reason of result.omitted) reportOmitted('drawing', reason, index);
			for (const note of result.notes) notes.add(note);
			links.push({ slide, page, box });
			if (layout === 'notes' && slide.notes) {
				const style = { family: 'Calibri', size: 11 };
				const width = Math.max(1, page.width - 2 * PDF_SLIDE_MARGIN);
				const lines = wrapPdfText(
					slide.notes,
					width,
					(text) => staticPdfText(text, style, fonts).width,
				);
				let sheet = page;
				let y = box.y + box.height + 24;
				for (const line of lines) {
					if (y > sheet.height - PDF_SLIDE_MARGIN) {
						sheet = new PdfVectorPage(page.width, page.height);
						sheet.concat([1, 0, 0, -1, 0, sheet.height]);
						pages.push(sheet);
						y = PDF_SLIDE_MARGIN + 11;
					}
					const text = staticPdfText(line, style, fonts);
					text.paint(sheet, PDF_SLIDE_MARGIN, y);
					if (text.missingGlyphs)
						reportOmitted('notes', 'Some notes characters have no available font.', index);
					y += 15;
				}
			}
		}
	}

	for (const { slide, page, box } of links) {
		for (const shape of slide.elements) {
			const action = shape.actionClick;
			if (shape.hidden || !action) continue;
			const dest =
				action.targetSlideIndex === undefined
					? undefined
					: destinations.get(action.targetSlideIndex);
			const uri =
				action.url && /^(?:https?:|mailto:|tel:)/i.test(action.url) ? action.url : undefined;
			if (!dest && !uri) continue;
			const x = box.x + (shape.x * box.width) / data.width;
			const y = page.height - box.y - (shape.y * box.height) / data.height;
			const right = x + (shape.width * box.width) / data.width;
			const bottom = y - (shape.height * box.height) / data.height;
			if (!Number.isFinite(x + y + right + bottom) || right <= x || y <= bottom) continue;
			page.annotate({
				kind: 'link',
				rect: [x, bottom, right, y],
				...(dest ? { dest } : { uri: uri! }),
			});
		}
	}
	const outline = [...destinations].map(([index, dest]) => ({
		title:
			resolveSlideTitle(data.slides[index]) ||
			data.slides[index]?.name?.trim() ||
			`Slide ${index + 1}`,
		dest,
	}));
	const level = pdfALevel(pages);
	const bytes = buildVectorPdf(pages, {
		outline,
		...(options.pdfA && { pdfA: true, pdfALevel: level }),
		...(options.now && { date: options.now }),
	});
	const report: PptxPdfReport = {
		pages: pages.length,
		embeddedFonts: [
			...new Set(
				pages.flatMap((page) => [...page.embeddedFonts.values()].map((font) => font.family)),
			),
		],
		substitutedFonts: [...new Set(pages.flatMap((page) => [...page.fonts.values()]))],
		omitted: [...omitted.values()],
		notes: [...notes],
		...(options.pdfA && { pdfA: { part: 2, level, conformant: level === 'U' } }),
	};
	return { bytes, report };
}
