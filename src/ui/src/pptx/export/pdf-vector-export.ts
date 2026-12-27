/**
 * Save a presentation as a vector PDF, the way every binding's PDF export calls it: each
 * selected slide is mounted by the binding (`mountSlide`, the same capture stage its picture
 * export uses), read into a display list and painted as paths, pictures and real text with the
 * deck's own embedded fonts subset into the file. Effects the PDF cannot express are pictures
 * of just those elements; a slide that cannot be read at all becomes one picture with its text
 * kept searchable. The result lists what was approximated, as codes a binding translates
 * (`pdf-export-diagnostics.ts`, `pdf-export-notice.ts`): the file is close to the slide, not
 * identical to it.
 */
import { collectLocalFontFiles } from '../../export/pdf-font-faces';
import { PdfFontSet, type PdfFontFile } from 'ooxml-core/pdf/write';
import {
	paintPptxPdfNotes,
	preparePptxPdfOutline,
	readPptxPdfNotesEquations,
	writePptxPdfOutline,
	writePptxPdfPages,
} from 'ooxml-core/pptx/pdf-export';
import { readElementParagraphs, resolveSlideOutlineElements } from '../render/outline-view';
import type { PptxSlide } from 'ooxml-core/pptx';
import { withInkShown } from '../render/ink-visibility';
import type { SlideSizeEmu } from '../render/slide-size';
import type { CanvasSize } from '../types';
import { distinctPdfDiagnostics, type PdfExportDiagnostic } from './pdf-export-diagnostics';
import { collectSlide, type CollectedSlide } from './pdf-vector-collect';
import type { DisplayItem } from './pdf-vector-display-list';
import { IDENTITY } from './pdf-vector-display-list';
import { optimizeSlideImages, type OptimizedImages } from './pdf-vector-optimize';
import { rasterizeIsolatedTiles } from './pdf-vector-raster';
import { externalFontCache } from './pdf-vector-raster-batch';
import type { PdfSlideSelection } from './pdf-vector-select';
import { selectPdfSlides } from './pdf-vector-select';
import type { RasterStrategyOptions } from './rasterize-element-strategy';

export interface VectorPdfExportOptions extends PdfSlideSelection {
	/** The document the stages are mounted in (fonts are read from its `@font-face` rules). */
	document: Document;
	/** The deck's slides, with optional metadata for links and bookmarks. */
	slides: readonly Partial<
		Pick<PptxSlide, 'hidden' | 'name' | 'elements' | 'notes' | 'notesSegments' | 'notesShapes'>
	>[];
	canvasSize: CanvasSize;
	/** `p:sldSz`, for an exact page size; the canvas size otherwise. */
	slideSize?: Pick<SlideSizeEmu, 'widthEmu' | 'heightEmu'>;
	/**
	 * Mount slide `index` laid out at the canvas size and resolve to its stage element once it
	 * has painted; `null` skips the slide. The stage stays mounted until the next call.
	 */
	mountSlide: (index: number) => Promise<HTMLElement | MountedPdfSlide | null | undefined>;
	/**
	 * Extra TrueType fonts to embed (subset). The deck's own embedded fonts are found in the
	 * page's `@font-face` rules; nothing is downloaded for the PDF.
	 */
	fonts?: readonly PdfFontFile[];
	/** Document title for the PDF's Info dictionary. */
	title?: string;
	/** Device pixels per CSS px for effects drawn as pictures. Default 2. */
	rasterScale?: number;
	/** Editor chrome the binding marks its own way (beyond `data-export-ignore`). */
	ignoreElement?: (element: Element) => boolean;
	/** The binding's html2canvas driver, the last resort for a picture capture. */
	html2canvasFallback?: RasterStrategyOptions['html2canvasFallback'];
	signal?: AbortSignal;
	onProgress?: (done: number, total: number) => void;
}

/** A mounted capture stage with the binding's html2canvas driver for it. */
export interface MountedPdfSlide {
	stage: HTMLElement;
	html2canvasFallback?: RasterStrategyOptions['html2canvasFallback'];
}

export interface VectorPdfSlideReport {
	/** 0-based slide index. */
	index: number;
	/** `vector` is paths and text (with any effects as pictures); `picture` is one image. */
	mode: 'vector' | 'picture';
	/** Elements of a `vector` slide drawn as pictures of just themselves. */
	pictures: number;
	diagnostics: PdfExportDiagnostic[];
}

export interface VectorPdfExportResult {
	blob: Blob;
	bytes: Uint8Array<ArrayBuffer>;
	slides: VectorPdfSlideReport[];
	/** Every distinct diagnostic of every slide, for one notice. */
	diagnostics: PdfExportDiagnostic[];
	/** Families embedded as subsets. */
	embeddedFonts: string[];
}

/** Export the selected slides as a vector PDF (see the module comment). */
export async function exportSlidesVectorPdf(
	options: VectorPdfExportOptions,
): Promise<VectorPdfExportResult> {
	const indexes = selectPdfSlides(options.slides, options);
	if (!indexes.length) throw new Error('There are no slides to export.');
	const localFonts = await collectLocalFontFiles(options.document);
	const fonts = new PdfFontSet([...(options.fonts ?? []), ...localFonts], {
		embedAll: options.publication?.pdfA === true,
	});
	const W = options.canvasSize.width,
		H = options.canvasSize.height;
	const externalFonts = externalFontCache(options.document);
	const reports: VectorPdfSlideReport[] = [];
	const optimizedImages: OptimizedImages = new Map();
	const slideSize =
		options.slideSize && options.slideSize.widthEmu > 0 && options.slideSize.heightEmu > 0
			? options.slideSize
			: undefined;
	const publication = options.publication;
	// Use the writer's US Letter fallback when the viewer has no authored paper size.
	const paper =
		publication?.layout && publication.layout !== 'slides'
			? {
					notesWidthEmu: (publication.paper?.width ?? 816) * 9525,
					notesHeightEmu: (publication.paper?.height ?? 1056) * 9525,
					...(publication.notesMaster && { notesMaster: publication.notesMaster }),
				}
			: {};
	function* outlineSlides() {
		for (const [progress, index] of indexes.entries()) {
			options.onProgress?.(progress, indexes.length);
			const slide = options.slides[index]!;
			const { title, body } = resolveSlideOutlineElements({
				elements: slide.elements?.filter((element) => !element.hidden) ?? [],
			});
			reports.push({ index, mode: 'vector', pictures: 0, diagnostics: [] });
			yield {
				index,
				title: title
					? readElementParagraphs(title)
							.map((row) => row.text)
							.join(' ')
					: '',
				body: body.flatMap(readElementParagraphs),
			};
		}
		options.onProgress?.(indexes.length, indexes.length);
	}
	const outline = publication?.outline && [...outlineSlides()];
	if (outline) await preparePptxPdfOutline(outline);
	const { bytes, pages, level } = outline
		? writePptxPdfOutline({
				slides: outline,
				fonts,
				width: (publication.paper?.width ?? 816) * 0.75,
				height: (publication.paper?.height ?? 1056) * 0.75,
				title: options.title,
				properties: publication.includeProperties ? publication.properties : undefined,
				pdfA: publication.pdfA,
				tagged: publication.tagged,
				signal: options.signal,
				onMissingGlyphs() {
					const report = reports.at(-1);
					if (report && !report.diagnostics.length)
						report.diagnostics.push({ code: 'unsearchableText' });
				},
			})
		: await writePptxPdfPages({
				data: { ...options.canvasSize, ...slideSize, ...paper, slides: options.slides },
				indexes,
				...(publication?.layout && { layout: publication.layout }),
				...(options.orderedSlideIndexes !== undefined && { preserveRepeatedSlides: true }),
				...(publication?.pdfA && { pdfA: true }),
				...(publication?.tagged && { tagged: true }),
				...(publication?.includeProperties &&
					publication.properties && { properties: publication.properties }),
				async paintNotes(page, slideBox, index, section) {
					const slide = options.slides[index]!;
					return paintPptxPdfNotes({
						page,
						slideBox,
						section,
						slide,
						fonts,
						equations: await readPptxPdfNotesEquations(slide),
						master: publication?.notesMaster,
						onMissingGlyphs: () => reports.at(-1)?.diagnostics.push({ code: 'unsearchableText' }),
					});
				},
				title: options.title,
				signal: options.signal,
				onProgress: options.onProgress,
				async prepareSlide(index) {
					const mounted = await options.mountSlide(index);
					if (!mounted && publication) throw new Error('Unable to capture a selected slide.');
					if (!mounted) return undefined;
					const stage = 'stage' in mounted ? mounted.stage : mounted;
					const html2canvasFallback =
						('stage' in mounted ? mounted.html2canvasFallback : undefined) ??
						options.html2canvasFallback;
					const collected: CollectedSlide = publication?.pictures
						? { items: [], pictures: 0, diagnostics: [] }
						: await withInkShown(stage, () =>
								collectSlide(stage, {
									canvasWidth: W,
									canvasHeight: H,
									fonts,
									externalFonts,
									...(options.rasterScale ? { rasterScale: options.rasterScale } : {}),
									...(html2canvasFallback ? { html2canvasFallback } : {}),
									...(options.ignoreElement ? { ignoreElement: options.ignoreElement } : {}),
								}),
							);
					let items: DisplayItem[] = collected.items;
					let mode: VectorPdfSlideReport['mode'] = 'vector';
					if (collected.picture || publication?.pictures) {
						mode = 'picture';
						const stageWidth = stage.offsetWidth || W;
						const stageHeight = stage.offsetHeight || H;
						// Tiled past the browser's canvas cap, like the PNG export: each tile is its own
						// picture on the page, so a high resolution is never clamped or refused.
						const tiles = await withInkShown(stage, () =>
							rasterizeIsolatedTiles(
								stage,
								stage,
								'subtree',
								{ x: 0, y: 0, width: stageWidth, height: stageHeight },
								stageWidth,
								stageHeight,
								{
									scale: ((options.rasterScale ?? 2) * W) / stageWidth,
									...(html2canvasFallback ? { html2canvasFallback } : {}),
									externalFonts,
								},
							),
						);
						const image = tiles?.length ? tiles : undefined;
						items = image
							? [
									...image.map((tile): DisplayItem => ({
										kind: 'image',
										matrix: IDENTITY,
										clips: [],
										alpha: 1,
										x: (tile.x * W) / stageWidth,
										y: (tile.y * H) / stageHeight,
										width: (tile.width * W) / stageWidth,
										height: (tile.height * H) / stageHeight,
										image: tile.image,
									})),
									...items,
								]
							: items;
						if (!image && publication)
							throw new Error('Unable to capture the selected slide picture.');
						if (!image) collected.diagnostics.push({ code: 'slideNotCaptured' });
					}
					if (options.optimizeFor === 'minimumSize')
						await optimizeSlideImages(items, optimizedImages, options.document);
					reports.push({
						index,
						mode,
						pictures: mode === 'vector' ? collected.pictures : 0,
						diagnostics: collected.diagnostics,
					});
					return { items, fonts };
				},
				onSlideRendered(index, { diagnostics }) {
					const report = reports.at(-1);
					if (report?.index === index)
						report.diagnostics = distinctPdfDiagnostics([...report.diagnostics, ...diagnostics]);
				},
			});
	if (publication?.pdfA && level !== 'U')
		throw new Error(
			'The selected content cannot be exported as PDF/A-2u with the available fonts.',
		);
	const embedded = new Set(
		pages.flatMap((page) =>
			[...page.embeddedFonts.values()]
				.filter((font) => font !== fonts.textLayer)
				.map((font) => font.family),
		),
	);
	return {
		blob: new Blob([bytes], { type: 'application/pdf' }),
		bytes,
		slides: reports,
		diagnostics: distinctPdfDiagnostics(reports.flatMap((report) => report.diagnostics)),
		embeddedFonts: [...embedded],
	};
}
