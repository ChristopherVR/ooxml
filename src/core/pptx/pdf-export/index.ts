import {
	collectSvgImages,
	descendantElements,
	hasOpenTypeFont,
	IDENTITY,
	loadOpenTypeReader,
	optimizePdfPicture,
	parseSvgMarkup,
	pdfCssTextWidth,
	pdfDataPictureResource,
	staticPdfFonts,
	type PdfImageResource,
	type PdfOptimizeOptions,
	type StaticPdfFontOptions,
} from '../../pdf/write';
import { assertWholePresentation } from '../core/core/runtime/slide-selection';
import type { PptxData, PptxElement, PptxImageLayout, PptxSlide } from '../core/types';
import { buildFieldSubstitutionContext } from '../core/utils/field-context';
import { flattenElementsDeep } from '../core/utils/flatten-elements';
import { naturalSizeAtDensity, pictureUrlDensity } from '../../drawingml/picture-density';
import { isTiledPicture } from '../../geometry/picture-tile';
import { designTextWidthEm } from '../../text/font-metrics/advance-width';
import { usesStaticChart } from '../converter/static-chart-types';
import { mayHaveObjectEffects } from '../converter/svg-object-needs';
import { drawPlacedLine } from '../converter/svg-placed-line';
import { usesSvgVerticalText } from '../converter/svg-text-runs';
import type { SvgTextMeasurer } from '../converter/svg-text-lines';
import { substituteFieldText } from '../core/utils/text-field-substitution';
import { directions, drawDirected, lineWidth } from './directions';
import { pptxPdfPictureKind } from './picture-mime';
import type { PptxPdfImageLoader } from './pictures';
import type { PptxPdfLayout } from './page-layout';
import { selectPptxPdfSlides, type PptxPdfSelection } from './selection';
import { validatePptxPdfLayout, validatePptxPdfPageSize, writePptxPdfPages } from './write-pages';

const firstFamily = (family: string) =>
	(family.split(',')[0] ?? '').trim().replace(/^['"]|['"]$/g, '');

export { writePptxPdfPages } from './write-pages';
export { paintPptxPdfNotes, readPptxPdfNotesEquations } from './notes-pages';
export { writePptxPdfOutline } from './outline';
export { preparePptxPdfOutline } from './directions';
export { exportPptxFilePdf } from './file-export';
export type { PptxPdfLayout } from './page-layout';
export type { PptxPdfSelection } from './selection';
export type { PptxPdfImageLoader } from './pictures';

export interface PptxPdfOptions extends StaticPdfFontOptions, PdfOptimizeOptions {
	/** Slide indices, zero-based. Ranges are inclusive. */
	slides?: PptxPdfSelection;
	includeHidden?: boolean;
	layout?: PptxPdfLayout;
	/** Include the deck's title, author, subject and keywords in PDF metadata. */
	documentProperties?: boolean;
	/** Tag each slide figure and its speaker notes in presentation order. */
	tagged?: boolean;
	/** Load an embedded raster part on a selected slide, for example `handler.getMediaArrayBuffer`. */
	loadImage?: PptxPdfImageLoader;
	now?: Date;
	/**
	 * Called before each slide is drawn, for a caller that limits time or work: the export rejects
	 * with what it throws. It must throw itself: a promise it returns is not awaited.
	 */
	onSlide?: (slide: Readonly<PptxSlide>) => void;
}

export interface PptxPdfReport {
	pages: number;
	embeddedFonts: string[];
	substitutedFonts: string[];
	omitted: { kind: string; reason: string; slides: number[] }[];
	notes: string[];
	pdfA?: { part: 2; level: 'B' | 'U'; conformant: boolean };
	/** Number of pictures downsampled/recompressed when `optimizeFor: 'minimumSize'` was requested. */
	downsampledPictures?: number;
}

/**
 * Writes selectable text and vector slides, notes or handouts without a browser. Data from a load
 * with `slideIndices` is rejected: the slide jumps, outline titles and report would number its
 * slides by their position in `slides`, not in the deck.
 */
export async function exportPptxPdf(data: PptxData, options: PptxPdfOptions = {}) {
	assertWholePresentation(data, 'export');
	const layout = options.layout ?? 'slides';
	validatePptxPdfLayout(layout);
	validatePptxPdfPageSize(data);
	const selected = selectPptxPdfSlides(data.slides, options.slides, options.includeHidden);
	if (!selected.length) throw new RangeError('The selection contains no visible slides.');
	const hasElement = (matches: (element: PptxElement) => boolean) =>
		selected.some((index) =>
			flattenElementsDeep(data.slides[index]!.elements).some(
				(element) => !element.hidden && matches(element),
			),
		);
	const [
		{ SvgExporter },
		chartPainter,
		tableStyler,
		notesPainter,
		printFields,
		pictures,
		equations,
		vertical,
		objectEffects,
	] = await Promise.all([
		import('../converter'),
		hasElement(usesStaticChart) ? import('../converter/static-chart') : undefined,
		hasElement((element) => element.type === 'table' && !!element.tableData?.tableStyleId)
			? import('../converter/static-table-style')
			: undefined,
		layout === 'notes' ? import('./notes-pages') : undefined,
		layout === 'notes' || (layout !== 'slides' && data.handoutMaster)
			? import('./print-fields')
			: undefined,
		options.loadImage ||
		selected.some((index) => {
			const slide = data.slides[index]!;
			return (
				slide.backgroundImage?.startsWith('blob:') ||
				(slide.backgroundImage?.startsWith('data:') &&
					slide.backgroundImageProperties?.imageEffects !== undefined) ||
				isTiledPicture(slide.backgroundImageProperties ?? {})
			);
		}) ||
		hasElement(
			(element) =>
				(element.type === 'image' || element.type === 'picture') &&
				Boolean(
					pptxPdfPictureKind(element.imageData) === 'legacy' ||
					(element.imageEffects &&
						(Number.isFinite(element.imageEffects.biLevel) ||
							element.imageEffects.grayscale ||
							element.imageEffects.lum ||
							element.imageEffects.brightness ||
							element.imageEffects.contrast ||
							element.imageEffects.saturation ||
							element.imageEffects.duotone ||
							element.imageEffects.clrChange ||
							element.imageEffects.colorWash)),
				),
		)
			? import('./pictures')
			: undefined,
		hasElement(
			(element) =>
				'textSegments' in element &&
				Boolean(element.textSegments?.some(({ equationXml }) => equationXml !== undefined)),
		)
			? import('./equations')
			: undefined,
		hasElement((element) =>
			element.type === 'table'
				? !!element.tableData?.rows.some(({ cells }) =>
						cells.some(({ style }) => usesSvgVerticalText(style?.textDirection)),
					)
				: 'textStyle' in element && usesSvgVerticalText(element.textStyle?.textDirection),
		)
			? import('../converter/svg-vertical-text')
			: undefined,
		hasElement(mayHaveObjectEffects) ? import('../converter/svg-pdf-effects') : undefined,
	]);
	const openType =
		options.openType ?? (hasOpenTypeFont(options.fonts) ? await loadOpenTypeReader() : undefined);
	const fonts = staticPdfFonts({ ...options, ...(openType && { openType }) });
	const substituteTextWidth = (text: string, style: Parameters<SvgTextMeasurer>[1]) => {
		if (fonts.prefers(style.family) || style.italic) return undefined;
		const em = designTextWidthEm(text, firstFamily(style.family), style.bold);
		return em === undefined ? undefined : em * style.size;
	};
	const notes = new Set<string>();
	const omitted = new Map<string, PptxPdfReport['omitted'][number]>();
	const images = new Map<string, PdfImageResource>();
	const optimizedHrefs = new Set<string>();
	const tileSize = (href: string, tile: PptxImageLayout) => {
		const image = images.get(href) ?? pdfDataPictureResource(href);
		if (image) {
			images.set(href, image);
			const natural = naturalSizeAtDensity(image, pictureUrlDensity(href));
			const width = natural.width * (tile.tileScaleX ?? 1);
			const height = natural.height * (tile.tileScaleY ?? 1);
			// The numbers of a PDF pattern have four decimals.
			if (Math.min(width, height) > 0.05 && Number.isFinite(width * height)) return natural;
		}
		notes.add('A tiled picture is stretched.');
		return undefined;
	};
	let downsampledPictures = 0;
	const metafileDrawings = new Map<string, Element>();
	const preparePictures = pictures?.presentationPictures(
		options.loadImage,
		images,
		() =>
			notes.add(
				'Picture effect conversion skipped an unreadable image or an unsupported effect combination.',
			),
		{
			fonts,
			...(options.fonts?.length && { fontFiles: options.fonts.map(({ data }) => data) }),
			drawings: metafileDrawings,
		},
	);
	const equation = equations?.pdfEquationPainter(fonts, () =>
		notes.add('An equation is written as text: no font has all of its characters.'),
	);
	const now = options.now ?? new Date();
	const reportOmitted = (kind: string, reason: string, index: number) => {
		const key = `${kind}\u0000${reason}`;
		const entry = omitted.get(key) ?? { kind, reason, slides: [] };
		if (!entry.slides.includes(index + 1)) entry.slides.push(index + 1);
		omitted.set(key, entry);
	};
	const { bytes, pages, level } = await writePptxPdfPages({
		data,
		indexes: selected,
		layout,
		...(options.documentProperties && data.coreProperties && { properties: data.coreProperties }),
		...(options.tagged && { tagged: true }),
		...(options.pdfA && { pdfA: true }),
		...(options.now && { date: options.now }),
		async prepareSlide(index) {
			const slide = data.slides[index]!;
			options.onSlide?.(slide);
			const fields = buildFieldSubstitutionContext({
				slide,
				headerFooter: data.headerFooter,
				customProperties: data.customProperties,
				firstSlideNumber: data.firstSlideNumber,
				now,
			});
			const prepared = preparePictures ? await preparePictures(slide) : slide;
			const tiles = pictures?.backgroundTiles(prepared, data.width, data.height, images, () =>
				notes.add('A slide background was stretched because its tile placement is out of range.'),
			);
			const styled = tableStyler?.withStaticTableStyles(prepared, data, (message) =>
				notes.add(message),
			);
			const markup = await drawDirected(() =>
				SvgExporter.exportSlide(styled ?? prepared, data.width, data.height, {
					...(tiles?.length && { transparentBackground: true }),
					backgroundPictureTiling: false,
					tileSize,
					...(data.theme?.fontScheme?.minorFont?.latin && {
						defaultFontFamily: data.theme.fontScheme.minorFont.latin,
					}),
					measureText: (text, style) =>
						substituteTextWidth(text, style) ?? lineWidth(text, style, fonts),
					substituteTextWidth,
					knowsTextWidth: (text, style) =>
						// Not a font that only stands in for the deck's (`fontSubstitutions`).
						fonts.fonts.some(
							({ family }) => family.toLowerCase() === firstFamily(style.family).toLowerCase(),
						) || substituteTextWidth(text, style) !== undefined,
					hasSymbolGlyph(family, character) {
						const code = character.codePointAt(0);
						if (code === undefined || !fonts.has(family)) return false;
						const face = fonts.pick(family, false, false, character);
						return (
							face?.family.toLowerCase() === family.toLowerCase() && Boolean(face.glyphOf(code))
						);
					},
					wrapSmartArtLabels: !!options.fonts?.length,
					physicalTextSize: true,
					placedLine: (line, measure, drawRuns) =>
						drawPlacedLine(line, measure, drawRuns, directions()?.displayOrder),
					markDirections: directions()?.markLineDirections,
					...(vertical && { verticalText: vertical.svgVerticalText }),
					objects: objectEffects?.pdfObjects(data, (reason) =>
						reportOmitted('effect', reason, index),
					),
					...(equation && { equation }),
					textPaths: false,
					hyperlinkColor: data.theme?.colorScheme?.hlink ?? data.themeColorMap?.hlink,
					fieldText: (segment) =>
						substituteFieldText(segment.text, segment.fieldType, fields, segment.style.language),
					...(chartPainter && {
						chartSvg: (element) => {
							if (!usesStaticChart(element)) return undefined;
							const markup = chartPainter.renderStaticChart(
								element,
								data.theme,
								pdfCssTextWidth(fonts),
							);
							if (markup) notes.add('Chart layout and formatting can differ from PowerPoint.');
							return markup;
						},
					}),
					onPlaceholder: (kind) => reportOmitted(kind, 'Only a placeholder was available.', index),
				}),
			);
			const svg = await parseSvgMarkup(markup);
			if (!svg) {
				reportOmitted('slide', 'The slide SVG could not be read.', index);
				return { items: [] };
			}
			pictures?.inlineMetafiles(svg, metafileDrawings);
			for (const child of descendantElements(svg)) {
				if (child.hasAttribute('data-unpainted-shadow'))
					reportOmitted('shadow', 'Scaled or skewed outer shadows are unavailable.', index);
				if (child.getAttribute('data-pptx-element') === 'chart')
					notes.add('Charts use the static renderer’s simplified plot and axes.');
				if (child.hasAttribute('data-flat-smartart'))
					notes.add('3-D SmartArt is drawn flat without its lighting or perspective.');
			}
			for (const href of collectSvgImages(svg)) {
				if (!images.has(href)) {
					const resource = pdfDataPictureResource(href);
					if (resource) images.set(href, resource);
				}
				if (options.optimizeFor === 'minimumSize' && !optimizedHrefs.has(href)) {
					const resource = images.get(href);
					if (resource) {
						optimizedHrefs.add(href);
						// Find drawn size from SVG <image> elements matching this href, defaulting to slide size.
						let drawnW = 0;
						let drawnH = 0;
						for (const el of descendantElements(svg)) {
							if (el.localName !== 'image') continue;
							const elHref = el.getAttribute('href') ?? el.getAttribute('xlink:href');
							if (elHref !== href) continue;
							const w = Number(el.getAttribute('width'));
							const h = Number(el.getAttribute('height'));
							if (w > drawnW) drawnW = w;
							if (h > drawnH) drawnH = h;
						}
						const optimized = await optimizePdfPicture(
							resource,
							drawnW || data.width || 960,
							drawnH || data.height || 540,
							options,
						);
						images.set(href, optimized.resource);
						if (optimized.downsampled) downsampledPictures++;
					}
				}
			}
			return {
				fonts,
				items: [
					...(tiles ?? []),
					{
						kind: 'svg',
						svg,
						images,
						matrix: IDENTITY,
						clips: [],
						alpha: 1,
						omitUnsupportedLayers: true,
					},
				],
			};
		},
		onSlideRendered(index, { omitted: reasons, notes: renderedNotes }) {
			for (const reason of reasons) reportOmitted('drawing', reason, index);
			for (const note of renderedNotes) notes.add(note);
		},
		...(printFields && {
			paintPrintFields: (page, index, sheetNumber) =>
				printFields.paintPptxPrintFields({
					page,
					data,
					index,
					sheetNumber,
					isNotes: layout === 'notes',
					...(layout === 'notes' && { preparePictures, preparedImages: images }),
					fonts,
					now,
					onOmitted: (reason) => reportOmitted('print field', reason, index),
				}),
		}),
		...(notesPainter && {
			paintNotes: async (page, box, index, section) =>
				notesPainter.paintPptxPdfNotes({
					page,
					section,
					slideBox: box,
					slide: data.slides[index]!,
					master: data.notesMaster,
					fonts,
					equations: await notesPainter.readPptxPdfNotesEquations(data.slides[index]!),
					onMissingGlyphs: () =>
						reportOmitted('notes', 'Some notes characters have no available font.', index),
				}),
		}),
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
		...(downsampledPictures > 0 ? { downsampledPictures } : {}),
	};
	return { bytes, report };
}
