/**
 * Saves a Word document as a real PDF, the way Word's Save As PDF does: selectable text in the
 * document's fonts (embedded as subsets when the host supplies them), vector borders, shading and
 * rules, charts, shapes and text boxes as vector drawings with real text, pictures at their own
 * resolution, watermarks, page borders and line numbers, on the pages Print Layout shows. It paints the
 * layout engine's result, so line and page breaks match the screen. No page is rasterised and no
 * print dialog opens. DOM-free: give a measurer to run it without a canvas.
 */
import { DocxPageLimitError } from './page-limit';
import { prepareListNumberFormats } from '../numbering-list-format';
import {
	loadWordHyphenation,
	refreshComputedFields,
	reviewDocumentFormatting,
	reviewFormattingWarnings,
	type DocumentModel,
	type ReviewDisplayMode,
} from '../index';
import { prepareDocxChartPainter } from '../chart-engine';
import { prepareDocxDiagramPreview } from '../diagram-paint';
import { compatibilityProfile } from '../compatibility';
import {
	createPageStories,
	type PlacedStory,
	layoutDocumentModel,
	withImportedContent,
	type LayoutBlockBox,
	type LayoutPageBox,
	type OversizedCantSplitRow,
	type TextMeasurer,
} from '../layout/index';
import {
	hasOpenTypeFont,
	loadOpenTypeReader,
	type PdfFontFile,
	type PdfPairKerning,
} from '../../pdf/write/pdf-embedded-font';
import { DocxPdfFontSet } from './pdf-font-set';
import { buildVectorPdf, PdfVectorPage, type PdfVectorOptions } from '../../pdf/write/pdf-vector';
import { DocxPdfFontFiles } from './font-files';
import { wordPdfSymbolUnicode } from './pdf-symbol-unicode';
import { createEstimatedMeasurer } from './estimated-measurer';
import { createFontFileMeasurer, type FontFileMeasurer } from './font-measurer';
import type { DocxPdfMarkupBalloons } from './pdf-balloon-items';
import { paintBlock, type DocxPdfPainter } from './pdf-blocks';
import { paintFootnotes } from './pdf-footnotes';
import { DocxPdfHooks } from './pdf-hooks';
import type { DocxPdfBookmarks } from './pdf-navigation';
import { blockPictures, pagePictures } from './pdf-objects';
import {
	lineNumberPainter,
	pageMarks,
	paintPageMarks,
	paintColumnSeparators,
	type DocxPdfPageMarks,
} from './pdf-page-marks';
import { DocxPdfPictures, type DocxPdfMedia, type DocxPdfPictureDecoder } from './pdf-pictures';
import {
	DocxPdfReportBuilder,
	pdfAConformance,
	pdfUaConformance,
	type DocxPdfReport,
} from './pdf-report';
import {
	paintStoryFloats,
	storyGraphicPictures,
	storyGraphics,
	type DocxPdfStoryGraphics,
} from './pdf-story-graphics';
import { DocxPdfText } from './pdf-text';
import { cssRgba } from './pdf-css-color';
import { displayedPageColor } from '../page-background';
import type { ClockFieldDefaults } from '../field-date';
import { preparePdfPageFill } from './pdf-page-fill';
import { roundWordPdfAdvance, wordPdfPt } from './pdf-units';
import { pairKerning } from '../../text/truetype/kerning';
import type { PdfAProfile } from '../../pdf/write/pdf-archive';
import type { PdfAttachment } from '../../pdf/write/pdf-attachments';
import type { PdfOptimizeOptions } from '../../pdf/write/pdf-picture-resource';
import { archiveOptions } from './pdf-archive-options';

export type {
	DocxPdfFontMeasurement,
	DocxPdfReport,
	DocxPdfOmittedKind,
	DocxPdfConformance,
	DocxPdfUaConformance,
} from './pdf-report';
export type { DocxPdfBookmarks } from './pdf-navigation';
export type { DocxPdfMarkupBalloons } from './pdf-balloon-items';
export type { DecodedPicture, DocxPdfMedia, DocxPdfPictureDecoder } from './pdf-pictures';

export interface DocxPdfOptions extends PdfOptimizeOptions {
	/** Pages to write, 1-based and inclusive; all by default. */
	pages?: 'all' | { from: number; to: number };
	/**
	 * `none` writes the document as it reads with changes accepted (Word's "Document"); `all`
	 * shows tracked changes as Print Layout's All Markup does (insertions underlined, deletions
	 * struck through in each author's colour, change bars) and comments as PDF notes; `original`
	 * writes it as it read before the changes (Word's Original view): inserted text and rows go,
	 * deleted text stays, formatting changes are undone and a paragraph whose mark was inserted joins
	 * the next one.
	 */
	markup?: 'none' | 'all' | 'original';
	/**
	 * Word's "Balloons" setting, with `markup: 'all'`. Pages with balloons are shrunk to leave a
	 * markup pane on the right, as Word prints them; each balloon is joined to its text by a
	 * dotted line, and comments stay PDF notes too. `commentsAndFormatting` (Word's default) shows
	 * comments and formatting changes ("Formatted: Font: Bold") in balloons and insertions and
	 * deletions in the text; `all` moves deletions to balloons ("Deleted: ..."); `comments` shows
	 * only comments in balloons (Word's "Show all revisions inline"); `none` draws no pane.
	 */
	markupBalloons?: DocxPdfMarkupBalloons;
	/**
	 * Word's "Create bookmarks using": `headings` (the default) turns headings into the PDF's
	 * outline, nested by level; `wordBookmarks` lists the document's own bookmarks (not hidden
	 * ones such as `_Toc`); `none` writes no outline.
	 */
	bookmarks?: DocxPdfBookmarks;
	/** Writes the title, author, subject and keywords into the PDF. On by default. */
	documentProperties?: boolean;
	/**
	 * Word's "Document structure tags for accessibility": a tagged PDF whose headings,
	 * paragraphs, lists, tables, figures (with their alternative text) and links read in order, with
	 * headers and footers as artifacts. On by default.
	 */
	taggedPdf?: boolean;
	/**
	 * Word's "PDF/A compliant": writes PDF/A-2 metadata (XMP), an sRGB output intent and the file
	 * identifier, and writes text in families no supplied font is named for with a supplied font
	 * that covers it (as a substitution) rather than an unembedded standard font. The file only
	 * conforms when every font is embedded, and then declares PDF/A-2u; `report.pdfA` says whether
	 * it does and at which level (see `docs/shared/pdf-export.md`, validated with veraPDF).
	 */
	pdfA?: boolean | PdfAProfile;
	/**
	 * Requested PDF/A-2 conformance level when `pdfA` is true: `'U'` (default) or `'A'` (requires
	 * structure tags, document language and alternative text on every figure). Only declared when
	 * every requirement is met.
	 */
	pdfALevel?: 'A' | 'U';
	/** Files associated with the PDF document. Requires PDF/A-3. */
	attachments?: readonly PdfAttachment[];
	/** Additional RDF descriptions, including extension schema declarations for custom XMP. */
	xmpExtensions?: string;
	/**
	 * Requests PDF/UA-1 (ISO 14289-1) accessibility metadata (`pdfuaid:part` = 1) and checks
	 * structure tags, embedded fonts, document title, language and figure alternative text.
	 * Declared only when every requirement is met; `report.pdfUa` reports conformance and issues.
	 */
	pdfUa?: boolean;
	/** Natural language of the document, e.g. `en-US`. */
	language?: string;
	/** Localized short-date number format for charts linked to workbook format ID 14. */
	shortDateFormat?: string;
	/**
	 * Font files to embed (TrueType). Text in a family with no file is written with the supplied
	 * file `fontSubstitutions` or the substitution table names for it (Carlito for Calibri,
	 * Liberation Serif for Times New Roman...), else with a standard PDF font. Without a
	 * `measurer`, the layout measures with these files (see `measurer`).
	 */
	fonts?: readonly PdfFontFile[];
	/**
	 * The host's font mapping: a document family to the supplied family that stands in for it
	 * (`{ 'Segoe UI': 'Noto Sans' }`), tried before the built-in substitution table.
	 */
	fontSubstitutions?: Readonly<Record<string, string>>;
	/** The document's picture parts (as `loadDocx` returns them, or a lookup). */
	media?: DocxPdfMedia;
	/** Decodes picture formats other than JPEG and PNG (GIF, BMP, TIFF...) to RGBA. */
	decodePicture?: DocxPdfPictureDecoder;
	/**
	 * Measures text for the layout. By default the supplied `fonts` measure it
	 * (`createFontFileMeasurer`: their advance widths, Word's kerning and line heights; families with
	 * no file are estimated and listed in `report.fontMeasurement`). Without font files, it uses
	 * known Office font metrics and estimates other advances. The UI supplies the canvas measurer.
	 */
	measurer?: TextMeasurer;
	/** How to paginate a `w:cantSplit` row taller than an empty page/column (`'split'` by default). */
	oversizedCantSplitRow?: OversizedCantSplitRow;
	/**
	 * Most pages the document may have, unlimited by default. The layout stops with a
	 * `DocxPageLimitError` (its `code` is `page-limit`) as soon as it needs one more.
	 */
	maxPages?: number;
	/**
	 * Called with the number of pages so far before each page is laid out, and again before its
	 * header and footer are placed and before it is written, for a caller that limits time or work:
	 * the export rejects with what it throws. An `AbortSignal` cannot do this, as no timer runs
	 * during the layout, and it must throw itself, not reject later. The number can go down
	 * again: a page can be laid out more than once, and a section on its own.
	 */
	onPage?: (pages: number) => void;
	/** The time DATE and TIME fields show; now by default. */
	now?: Date;
	/**
	 * The machine's date and time formats for DATE and TIME fields without a `\@` picture, as
	 * Word takes them from the system (`{ date: 'dd/MM/yyyy', time: 'HH:mm', language: 'en-GB' }`).
	 * Without them each field takes Word 16's default for its language (`ClockFieldDefaults`).
	 */
	clockDefaults?: ClockFieldDefaults;
	/**
	 * Word's display language for the words `PAGEREF \p` shows ("above", "below", "on page N"),
	 * which Word writes in its own language rather than the field's. English by default.
	 */
	pageReferenceLanguage?: string;
	signal?: AbortSignal;
}

export interface DocxPdfResult {
	bytes: Uint8Array<ArrayBuffer>;
	blob: Blob;
	report: DocxPdfReport;
}

const PT_PER_PX = 0.75;

function selectedPages(count: number, pages: DocxPdfOptions['pages']): number[] {
	const all = Array.from({ length: count }, (_, index) => index);
	if (!pages || pages === 'all') return all;
	const from = Math.max(1, Math.floor(pages.from));
	const to = Math.min(count, Math.floor(pages.to));
	return all.filter((index) => index + 1 >= from && index + 1 <= to);
}

/** What a page draws besides its text flow (`pdf-page-marks.ts`, `pdf-story-graphics.ts`). */
interface PageExtras {
	marks: DocxPdfPageMarks | undefined;
	graphics: DocxPdfStoryGraphics | undefined;
	measurer: TextMeasurer;
	implicitEndParagraphId: string | undefined;
	/** The watermark painter, loaded only when a page has a watermark. */
	watermark: typeof import('./pdf-watermark').paintWatermark | undefined;
}

/** Paints one laid-out page. */
function paintPage(
	basePainter: DocxPdfPainter,
	page: LayoutPageBox,
	stories: readonly PlacedStory[],
	model: DocumentModel,
	report: DocxPdfReportBuilder,
	{ marks, graphics, measurer, watermark, implicitEndParagraphId }: PageExtras,
): void {
	const painter = { ...basePainter, pageHeightPx: page.heightPx };
	const pdf = painter.page;
	// Word measures down from the page's own height (16838 twips is 841.9 pt), not from the page box
	// it rounds up to 1/600 inch: its baselines are 841.9 pt less whole 1/600 inch steps (#382).
	pdf.concat([PT_PER_PX, 0, 0, -PT_PER_PX, 0, page.heightPx * PT_PER_PX]);
	const hooks = painter.hooks;
	hooks?.startPage(pdf, page);
	// Page borders, watermarks and floats behind the header and footer are
	// pagination artifacts in a tagged PDF (PDF/UA: all content is tagged or an artifact).
	const decoration = (paint: () => void) => (hooks ? hooks.tagger.asArtifact(paint) : paint());
	const marked = Boolean(marks?.borders);
	if (
		marked ||
		graphics?.watermark ||
		graphics?.pictureWatermark ||
		graphics?.floats.some((float) => float.behindText)
	)
		decoration(() => {
			paintPageMarks(painter, page, marks, 'back', model, report);
			watermark?.(painter, graphics, page, measurer);
			paintStoryFloats(painter, graphics, 'header', true);
			paintStoryFloats(painter, graphics, 'footer', true);
		});
	const floats = page.floats ?? [];
	const paintFloat = (float: (typeof floats)[number]) =>
		painter.pictures.draw(pdf, float, float.xPx, float.yPx, true);
	const placeFloat = (float: (typeof floats)[number]) =>
		hooks ? hooks.float(float, () => paintFloat(float)) : paintFloat(float);
	for (const float of floats) if (float.behindText) placeFloat(float);
	// Page stories are pagination artifacts. Paint together on column pages so the full-width
	// header remains a text block separate from the first column immediately below it.
	const paintStories = (kind: 'header' | 'footer') => {
		for (const story of stories)
			if (story.kind === kind) {
				hooks?.story(story.source);
				for (const [index, block] of story.blocks.entries())
					paintBlock(painter, block, story.x, story.y, story.blocks[index + 1]);
				hooks?.story(undefined);
			}
		paintStoryFloats(painter, graphics, kind, false);
	};
	const artifact = (paint: () => void, subtype: 'Header' | 'Footer') =>
		hooks && stories.some((story) => story.kind === subtype.toLowerCase())
			? hooks.tagger.asArtifact(paint, subtype)
			: paint();
	artifact(() => paintStories('header'), 'Header');
	const footerWithHeader =
		page.columns.length > 1 && stories.some((story) => story.kind === 'header');
	if (footerWithHeader) artifact(() => paintStories('footer'), 'Footer');
	const afterLine = lineNumberPainter(painter, marks?.lineNumbers, model, measurer);
	const body = afterLine ? { ...painter, afterLine } : painter;
	const anchored: { block: LayoutBlockBox; x: number }[] = [];
	for (const column of page.columns) {
		const x = page.marginLeftPx + column.xPx;
		for (const [index, block] of column.blocks.entries()) {
			// The required end mark affects pagination but is not printable content.
			if (block.blockId === implicitEndParagraphId) continue;
			if (block.floating) anchored.push({ block, x });
			else paintBlock(body, block, x, page.marginTopPx, column.blocks[index + 1]);
		}
	}
	paintFootnotes(painter, page);
	if (!footerWithHeader) artifact(() => paintStories('footer'), 'Footer');
	for (const { block, x } of anchored) paintBlock(painter, block, x, page.marginTopPx);
	for (const float of floats) if (!float.behindText) placeFloat(float);
	paintColumnSeparators(painter, page);
	if (marked) decoration(() => paintPageMarks(painter, page, marks, 'front', model, report));
	hooks?.endPage();
}

function withImplicitEndParagraph(model: DocumentModel): DocumentModel {
	const tail = model.blocks.at(-1);
	if (tail?.type !== 'table') return model;
	const used = new Set(model.blocks.map(({ id }) => id));
	const prefix = `${tail.id}-implicit-end-paragraph`;
	let id = prefix;
	for (let suffix = 1; used.has(id); suffix++) id = `${prefix}-${suffix}`;
	return { ...model, blocks: [...model.blocks, { type: 'paragraph', id, runs: [] }] };
}

/** Writes `model` as a PDF (see the module comment). */
export async function exportDocxPdf(
	model: DocumentModel,
	options: DocxPdfOptions = {},
): Promise<DocxPdfResult> {
	const { signal, maxPages, onPage } = options;
	signal?.throwIfAborted();
	if (
		maxPages !== undefined &&
		maxPages !== Infinity &&
		!(Number.isInteger(maxPages) && maxPages > 0)
	)
		throw new RangeError(`maxPages must be a positive integer or Infinity, not ${maxPages}.`);
	model = withImportedContent(model);
	// A catalog not read by `loadDocx` may use a number format that loads on demand.
	await prepareListNumberFormats(model.numberingCatalog);
	const mode: ReviewDisplayMode =
		options.markup === 'all' ? 'all' : options.markup === 'original' ? 'original' : 'final';
	// The document's own embedded faces stand behind the host's files. Their reader loads only
	// for a document that embeds fonts, so other exports do not download it.
	const supplied = options.fonts ?? [];
	const fonts = model.embeddedFonts?.length
		? [
				...supplied,
				...(await (await import('../embedded-fonts')).embeddedFontFiles(model, supplied)),
			]
		: supplied;
	const openType = hasOpenTypeFont(fonts) ? await loadOpenTypeReader() : undefined;
	const files = new DocxPdfFontFiles(fonts, options.fontSubstitutions, openType?.keying);
	// The symbol fonts' glyph tables load with the export, not with the docx entry points.
	const [symbols, extras, { DocxPdfDrawings }, englishHyphenation] = await Promise.all([
		import('../../text/symbol-fonts'),
		import('./pdf-text-extras'),
		import('./pdf-drawings'),
		loadWordHyphenation(model),
		prepareDocxChartPainter(model),
		prepareDocxDiagramPreview(model),
	]);
	const symbolGlyph = extras.wordSymbolGlyph();
	// Word 14 uses the legacy pairs even if the face also supplies OpenType positioning.
	const compatibility = compatibilityProfile(model).generation;
	const kerningSource = compatibility === 'legacy' ? 'kern' : 'opentype';
	const readKerning: PdfPairKerning = (font) => pairKerning(font, kerningSource);
	const fileMeasurer: FontFileMeasurer | undefined =
		options.measurer || !files.faces.length
			? undefined
			: createFontFileMeasurer(files, { symbolGlyph, pairKerning: readKerning });
	const measurer = options.measurer ?? fileMeasurer ?? createEstimatedMeasurer();
	const report = new DocxPdfReportBuilder();
	const glyphFallback =
		files.faces.length && !measurer.handlesGlyphFallback
			? files.glyphFallback.bind(files)
			: undefined;
	const hasSymbolFont = files.faces.length
		? (family: string) => {
				const matched = files.match(family);
				return Boolean(matched && files.face(matched.family, false, false)?.font.symbolEncoded);
			}
		: undefined;
	// Word shows legacy form-field shading in the editor and suppresses it on printed pages.
	const computed = refreshComputedFields({ ...model, formFieldShading: false });
	const structure = mode === 'all' ? undefined : await import('../review-final-structure');
	const projected = reviewDocumentFormatting(
		structure
			? mode === 'original'
				? structure.originalReviewStructure(computed)
				: structure.finalReviewStructure(computed)
			: computed,
		mode,
	);
	const balloonMode = options.markupBalloons ?? 'commentsAndFormatting';
	const now = options.now ?? new Date();
	const fieldOptions = {
		...(options.shortDateFormat && { shortDateFormat: options.shortDateFormat }),
		...(options.clockDefaults && { clockDefaults: options.clockDefaults }),
		...(options.pageReferenceLanguage && { pageReferenceLanguage: options.pageReferenceLanguage }),
		refreshPageReferences: true,
	};
	// Word supplies a required end paragraph when the body ends with a table. Keep it in
	// the print projection only, so a PDF export never edits the authored document.
	const printModel = withImplicitEndParagraph(projected.model);
	const implicitEndParagraphId =
		printModel !== projected.model ? printModel.blocks.at(-1)?.id : undefined;
	// Deletions shown in balloons leave the text, as Word's "Show revisions in balloons" does.
	const layout = layoutDocumentModel(printModel, measurer, {
		reviewDisplayMode: mode === 'all' && balloonMode === 'all' ? 'simple' : mode,
		includeLineEndMarks: true,
		now,
		...fieldOptions,
		...(englishHyphenation && { englishHyphenation }),
		...(glyphFallback ? { fontForGrapheme: glyphFallback } : {}),
		...(hasSymbolFont ? { hasSymbolFont } : {}),
		...(options.oversizedCantSplitRow
			? { oversizedCantSplitRow: options.oversizedCantSplitRow }
			: {}),
		...((maxPages !== undefined || onPage) && {
			beforePage(pages: number) {
				if (maxPages !== undefined && pages > maxPages) throw new DocxPageLimitError(maxPages);
				onPage?.(pages);
			},
		}),
	});
	for (const message of [
		...layout.approximations,
		...reviewFormattingWarnings(projected.diagnostics),
	])
		report.note(message);
	const indices = selectedPages(layout.pages.length, options.pages);
	if (!indices.length) throw new RangeError('The page range selects no page of the document.');
	const placeStories = createPageStories(
		projected.model,
		layout.pages,
		measurer,
		{
			reviewDisplayMode: mode,
			includeLineEndMarks: true,
			...fieldOptions,
			...(englishHyphenation && { englishHyphenation }),
			...(glyphFallback ? { fontForGrapheme: glyphFallback } : {}),
			...(hasSymbolFont ? { hasSymbolFont } : {}),
		},
		(message) => report.note(message),
		now,
	);
	const selectedSet = indices.length === layout.pages.length ? undefined : new Set(indices);
	const stories = layout.pages.map((_, index) => {
		if (selectedSet && !selectedSet.has(index)) return [];
		onPage?.(layout.pages.length);
		return placeStories(index);
	});
	const marks = pageMarks(projected.model, layout.pages);
	const graphics = storyGraphics(stories, mode);
	const text = new DocxPdfText(
		new DocxPdfFontSet(fonts, {
			roundWidths: roundWordPdfAdvance,
			embedAll: !!(options.pdfA || options.pdfUa),
			...(openType && { openType }),
			substitute: (family) =>
				files.match(family, model.fontFallbacks?.get(family.toLowerCase()))?.family,
			symbolGlyph,
			pairKerning: readKerning,
			symbolUnicode: wordPdfSymbolUnicode,
		}),
		measurer,
		report,
		compatibility,
		symbols,
		extras,
	);
	text.leaders = extras;
	text.rasterizeTextScenes = !options.pdfA && !options.pdfUa;
	// Colour glyphs (emoji) load only with a supplied font that has colour layers.
	if (text.fonts.fonts.some((face) => face.font.tables.has('COLR')))
		text.colour = await import('./pdf-colour-glyphs');
	const pictures = new DocxPdfPictures(options.media, options.decodePicture, report, {
		...(options.optimizeFor ? { optimizeFor: options.optimizeFor } : {}),
		...(options.targetPpi !== undefined ? { targetPpi: options.targetPpi } : {}),
		...(options.jpegQuality !== undefined ? { jpegQuality: options.jpegQuality } : {}),
	});
	pictures.drawings = new DocxPdfDrawings(pictures, text, report, fonts);
	pictures.drawings.document = model;
	function* selectedPictures() {
		for (const index of indices) {
			yield* pagePictures(layout.pages[index]!);
			for (const story of stories[index] ?? []) yield* blockPictures(story.blocks);
			const pageGraphics = graphics[index];
			if (pageGraphics) yield* storyGraphicPictures(pageGraphics);
		}
	}
	await pictures.prepare(selectedPictures());
	const watermark = graphics.some((entry) => entry?.watermark || entry?.pictureWatermark)
		? (await import('./pdf-watermark')).paintWatermark
		: undefined;
	const tagged = options.taggedPdf !== false;
	const balloons =
		mode === 'all' && balloonMode !== 'none'
			? new (await import('./pdf-balloon-items')).DocxPdfBalloons(
					projected.model,
					balloonMode,
					true,
					text,
					report,
				)
			: undefined;
	const hooks = new DocxPdfHooks(projected.model, {
		tagged,
		bookmarks: options.bookmarks ?? 'headings',
		mode,
		...(balloons ? { balloons } : {}),
	});
	pictures.drawings.hooks = hooks;
	const pages: PdfVectorPage[] = [];
	const background = cssRgba(displayedPageColor(projected.model));
	const pageFill = await preparePdfPageFill(projected.model.pageFill, {
		partResource: (partName) => pictures.partResource(partName),
		note: (message) => report.note(message),
	});
	for (const index of indices) {
		signal?.throwIfAborted();
		onPage?.(layout.pages.length);
		const page = layout.pages[index]!;
		report.page = index + 1;
		text.pageHeightPx = page.heightPx;
		// Word writes the page box in whole 1/600 inch: A4 is 595.32 x 841.92 pt.
		const pdf = new PdfVectorPage(
			wordPdfPt(page.widthPx * PT_PER_PX),
			wordPdfPt(page.heightPx * PT_PER_PX),
			{ deviceGrayForNeutral: true },
		);
		if (background && background.a > 0) {
			if (hooks.tagger.enabled) pdf.beginArtifact('Layout');
			pdf.save();
			pdf.fillColor(background.r, background.g, background.b);
			pdf.rect(0, 0, pdf.width, pdf.height);
			pdf.op('f');
			pdf.restore();
			if (hooks.tagger.enabled) pdf.endMarked();
		}
		if (pageFill) {
			if (hooks.tagger.enabled) pdf.beginArtifact('Layout');
			pageFill(pdf);
			if (hooks.tagger.enabled) pdf.endMarked();
		}
		const shrink = hooks.options.balloons?.frame(page);
		if (shrink) pdf.concat(shrink.matrix);
		paintPage(
			{
				page: pdf,
				text,
				pictures,
				hooks,
				opaqueBorders: typeof options.pdfA === 'object' && options.pdfA.part === 1,
			},
			page,
			stories[index] ?? [],
			projected.model,
			report,
			{
				marks: marks[index],
				graphics: graphics[index],
				measurer,
				watermark,
				implicitEndParagraphId,
			},
		);
		pages.push(pdf);
	}
	const { outline, unresolved } = hooks.navigation.finish();
	hooks.tagger.finish();
	if (unresolved.length)
		report.note(
			`Links to bookmarks on no page written stay plain text: ${unresolved.slice(0, 5).join(', ')}${unresolved.length > 5 ? '...' : ''}.`,
		);
	if (fileMeasurer)
		report.measured(
			[...fileMeasurer.families].map(([family, match]) =>
				match
					? { family, font: match.family, source: match.source }
					: { family, font: null, source: 'estimated' as const },
			),
		);
	const properties = options.documentProperties === false ? undefined : model.properties;
	const built = report.build(pages.length);
	const check = {
		tagged,
		...(tagged ? { structure: hooks.tagger.root } : {}),
		...(options.language ? { language: options.language } : {}),
		...(properties?.title ? { title: properties.title } : {}),
	};
	const archive = archiveOptions(options, pages);
	if (archive) built.pdfA = pdfAConformance(built, pages, check, archive.profile, archive.issues);
	if (options.pdfUa) built.pdfUa = pdfUaConformance(built, pages, check);
	const info: PdfVectorOptions = {
		deviceRgbPageGroup: true,
		...(properties?.title ? { title: properties.title } : {}),
		...(properties?.creator ? { author: properties.creator } : {}),
		...(properties?.subject ? { subject: properties.subject } : {}),
		pageRgbTransparencyGroup: true,
		...(properties?.keywords ? { keywords: properties.keywords } : {}),
		...(options.language ? { language: options.language } : {}),
		...(tagged ? { structure: hooks.tagger.root } : {}),
		...(outline.length ? { outline } : {}),
		...(archive && built.pdfA
			? {
					pdfA: true,
					pdfAPart: built.pdfA.part,
					pdfALevel: built.pdfA.level,
					attachments: archive.attachments,
					...(archive.xmpExtensions ? { xmpExtensions: archive.xmpExtensions } : {}),
					...(options.now ? { date: options.now } : {}),
				}
			: {}),
		...(options.pdfUa && built.pdfUa?.conformant
			? { pdfUa: true, ...(options.now ? { date: options.now } : {}) }
			: {}),
	};
	const bytes = buildVectorPdf(pages, info);
	return { bytes, blob: new Blob([bytes], { type: 'application/pdf' }), report: built };
}
