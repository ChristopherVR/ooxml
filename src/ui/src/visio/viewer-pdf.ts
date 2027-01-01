import type { VisioDocument } from 'ooxml-core/visio';
import { symbolTextFallback } from 'ooxml-core/text';
import { loadOpenTypeReader, PdfFontSet, type PdfFontFile } from 'ooxml-core/pdf/write';
import {
	buildVectorPdf,
	pdfAPageIssues,
	PdfVectorPage,
	type PdfImageResource,
} from 'ooxml-core/pdf/write';
import { prepareVisioCharts } from './chart-painter';
import { writePageSvg } from './export-svg';
import { BLURRED_DASHES, withCopies } from './pdf-copies';
import {
	collectSvgImages,
	convertSvgPage,
	drawSvgTextLayer,
	loadSvgRegions,
	prepareSvgText,
	type SvgPageConversion,
} from 'ooxml-core/pdf/write';
import { rasterizePage } from './viewer-export';
import { loadVisioSolids, VISIO_PICTURE_FILTER_NOTE } from 'ooxml-core/visio/ui';
import { loadPicturePainter } from './picture-filter';
import { bakeEffects } from './pdf-effect-pictures';
import { bakePictureTones } from './pdf-picture-tone';
import { MAX_WIDENED_PICTURES } from './render-resources';
import { drawingFontFamily, namedFontFamily, pdfFontFamily } from './font-stack';
import { decodePdfImage } from '../export/pdf-image';

/** Which pages the PDF holds. Background pages are always drawn behind the pages that use them. */
export interface PdfExportOptions {
	/** `current` exports only `pageIndex` (a foreground page); default `all`. */
	scope?: 'all' | 'current';
	pageIndex?: number;
	/** 1-based inclusive range over the foreground pages. */
	from?: number;
	to?: number;
	/**
	 * Fonts to embed (TrueType as a subset, OpenType with CFF outlines whole) so text outside WinAnsi, or in a typeface the standard
	 * fonts do not match, stays real text. The host supplies the bytes; none are bundled.
	 */
	fonts?: readonly PdfFontFile[];
	/**
	 * Write PDF/A-2u (ISO 19005-2). Every font must be embedded then: text takes one of `fonts`
	 * when its own typeface is not among them, and a page with text none of them covers becomes a
	 * picture. A file that cannot conform is written without the claim (`PdfExportResult.pdfA`).
	 */
	pdfA?: boolean;
}

export interface PdfPageReport {
	/** Index in the document's page list. */
	index: number;
	name: string;
	/** `vector` is real paths and text; `picture` is a raster of the page, with `fallback` saying why. */
	mode: 'vector' | 'picture';
	fallback: string[];
	/** Effects the vector page leaves out or simplifies. */
	degraded: string[];
}

export interface PdfExportResult {
	blob: Blob;
	pages: PdfPageReport[];
	/** Families of the supplied fonts that were embedded as subsets. */
	embeddedFonts: string[];
	/** Supplied fonts that were not embedded (unknown or damaged outlines, or the licence forbids it). */
	refusedFonts: string[];
	/** Set when PDF/A was asked for. */
	pdfA?: {
		/** Whether the file declares PDF/A-2u. */
		conformant: boolean;
		/** Pages whose size PDF/A does not allow (a side over 200 inches, or under 3 points). */
		oversized: string[];
	};
}

const MAX_PAGES = 2000;
const MAX_IMAGES_PER_PAGE = 500;
const MAX_NAMED_FONTS = 10;
const SIMPLER_EFFECTS =
	'Some glows, shadows and reflections with text or pictures are simplified: they follow the box of a picture or are not blurred.';

/** The foreground page indexes a PDF export covers. */
export function pdfPageIndexes(model: VisioDocument, options: PdfExportOptions = {}): number[] {
	const foreground = model.pages.flatMap((page, index) => (page.isBackground ? [] : [index]));
	if (options.scope === 'current') {
		const index = options.pageIndex ?? -1;
		return foreground.includes(index) ? [index] : [];
	}
	const from = Math.max(1, Math.floor(options.from ?? 1));
	const to = Math.min(foreground.length, Math.floor(options.to ?? foreground.length));
	return foreground.slice(from - 1, to).slice(0, MAX_PAGES);
}

/** A page that would break PDF/A as a picture page, and a note about typefaces it replaced. */
function archivedPage(
	converted: SvgPageConversion,
	families: readonly string[],
): SvgPageConversion {
	if (!converted.page) return converted;
	const issues = pdfAPageIssues(converted.page);
	const picture = (reason: string): SvgPageConversion => ({ fallback: [reason], degraded: [] });
	if (issues.includes('fonts'))
		return picture('PDF/A needs every font embedded, and no supplied font covers all of its text');
	if (issues.includes('nesting')) return picture('its groups are nested deeper than PDF/A allows');
	if (!families.length) return converted;
	const names = families.slice(0, MAX_NAMED_FONTS).join(', ');
	return {
		...converted,
		degraded: [
			...converted.degraded,
			`Text in ${names} uses a supplied font instead, because PDF/A needs every font embedded.`,
		],
	};
}

/**
 * Pages as a PDF, with what prints rather than what shows (`visioOutputDocument`): vector paths, real (selectable) text and embedded pictures. Text uses the
 * 14 standard fonts (not embedded) unless the host passes `fonts`, which are subset and embedded.
 * Gradients are PDF shadings, in outlines too; shadows, glows and blurred reflections are small
 * pictures, and soft edges and the fade of a reflection are soft masks. A page the vector path cannot represent (text no
 * supplied font covers, charts) becomes a picture page with its text as an invisible, selectable layer
 * over the picture. The report says which and why (`PdfPageReport.degraded` and `fallback`). With `pdfA`, a page that would break PDF/A is a picture too.
 */
export async function exportDocumentPdfDetailed(
	doc: Document,
	model: VisioDocument,
	options: PdfExportOptions = {},
): Promise<PdfExportResult> {
	const held: (() => void)[] = [];
	try {
		return await exportPages(doc, model, options, held);
	} finally {
		for (const drop of held) drop();
	}
}

/** `held` lets go of the filtered pictures. */
async function exportPages(
	doc: Document,
	model: VisioDocument,
	options: PdfExportOptions,
	held: (() => void)[],
): Promise<PdfExportResult> {
	const indexes = pdfPageIndexes(model, options);
	if (!indexes.length) throw new Error('The drawing has no foreground pages to export.');
	// Charts are drawn by the chart painter, which a drawing without one never loads.
	await prepareVisioCharts(model)?.catch(() => undefined);
	const fontSet = new PdfFontSet(options.fonts, {
		embedAll: options.pdfA === true,
		...(options.fonts?.length && { openType: await loadOpenTypeReader() }),
	});
	const pages: PdfVectorPage[] = [];
	const reports: PdfPageReport[] = [];
	for (const index of indexes) {
		const source = model.pages[index]!;
		const exported = writePageSvg(model, index, { output: 'print' }, 0);
		const parsed = new DOMParser().parseFromString(exported.svg, 'image/svg+xml').documentElement;
		// A bullet in Symbol or Wingdings needs its Unicode sign in the fonts a PDF has.
		for (const node of parsed.querySelectorAll('text[font-family]')) {
			const family = drawingFontFamily(node.getAttribute('font-family')!);
			if (node.childElementCount || fontSet.has(family)) continue;
			node.textContent = symbolTextFallback(family, node.textContent) ?? node.textContent;
		}
		const images = new Map<string, PdfImageResource>();
		const unfiltered: string[] = [];
		if (parsed.querySelector('[data-picture-filter]')) {
			const painter = await loadPicturePainter().catch(() => undefined);
			const hold = painter?.filterHold();
			if (hold) held.push(() => painter!.dropFiltered(hold));
			if (!hold || !(await painter!.bakePictureFilters(parsed, hold)))
				unfiltered.push(VISIO_PICTURE_FILTER_NOTE);
			// Those of the last page were kept till now, since this one often has them too.
			if (held.length > 1) held.shift()!();
		}
		// Without a font to embed, text makes the page a picture, which has its effects.
		const archived =
			options.pdfA && !fontSet.fonts.length && !!parsed.querySelector('text')?.textContent.trim();
		// After the filters above, since a glow or a reflection shows what is in a picture.
		const simpler = !archived && (await bakeEffects(doc, parsed, images, fontSet));
		await bakePictureTones(doc, parsed, images);
		if (parsed.querySelector(BLURRED_DASHES)) await loadVisioSolids().catch(() => undefined);
		const hrefs = collectSvgImages(parsed).slice(0, MAX_IMAGES_PER_PAGE + MAX_WIDENED_PICTURES);
		for (const href of hrefs) {
			if (images.has(href)) continue;
			const decoded = await decodePdfImage(doc, href);
			if (decoded) images.set(href, decoded);
		}
		// Typefaces of the page that no supplied font is named for.
		const missing = new Set<string>();
		const familyOf = (value: string) => {
			const family = pdfFontFamily(value, fontSet);
			if (!fontSet.has(family)) missing.add(namedFontFamily(value) || 'sans-serif');
			return family;
		};
		await prepareSvgText(parsed, fontSet, familyOf);
		let converted = convertSvgPage(
			withCopies(parsed),
			exported.width,
			exported.height,
			images,
			fontSet,
			familyOf,
			await loadSvgRegions(parsed),
		);
		if (simpler) converted.degraded.push(SIMPLER_EFFECTS);
		if (options.pdfA) converted = archivedPage(converted, [...missing]);
		if (converted.page) {
			pages.push(converted.page);
			reports.push({
				index,
				name: source.name,
				mode: 'vector',
				fallback: [],
				degraded: [...converted.degraded, ...unfiltered],
			});
			continue;
		}
		const canvas = await rasterizePage(doc, model, index, 'print');
		const jpeg = await new Promise<Blob>((resolve, reject) =>
			canvas.toBlob(
				(blob) => (blob ? resolve(blob) : reject(new Error('picture'))),
				'image/jpeg',
				0.92,
			),
		);
		const page = new PdfVectorPage(exported.width * 72, exported.height * 72);
		page.save();
		page.concat([page.width, 0, 0, page.height, 0, 0]);
		page.drawImage({
			width: canvas.width,
			height: canvas.height,
			data: new Uint8Array(await jpeg.arrayBuffer()),
			filter: 'DCTDecode',
		});
		page.restore();
		// The picture shows the text; this layer keeps it selectable and readable by assistive tools.
		await drawSvgTextLayer(page, parsed, fontSet, (value) => pdfFontFamily(value, fontSet));
		pages.push(page);
		reports.push({
			index,
			name: source.name,
			mode: 'picture',
			fallback: converted.fallback,
			degraded: unfiltered,
		});
	}
	// What `archivedPage` cannot repair keeps the claim out of the file.
	const oversized = options.pdfA
		? reports.filter((_, i) => pdfAPageIssues(pages[i]!).length).map((report) => report.name)
		: [];
	const conformant = options.pdfA === true && !oversized.length;
	const bytes = buildVectorPdf(pages, conformant ? { pdfA: true, pdfALevel: 'U' } : {});
	const families = new Set((options.fonts ?? []).map((file) => file.family));
	const embedded = new Set(
		pages.flatMap((page) =>
			[...page.embeddedFonts.values()]
				.filter((font) => font !== fontSet.textLayer)
				.map((font) => font.family),
		),
	);
	return {
		blob: new Blob([bytes], { type: 'application/pdf' }),
		pages: reports,
		embeddedFonts: [...embedded],
		refusedFonts: [...families].filter(
			(family) => !fontSet.fonts.some((font) => font.family === family),
		),
		...(options.pdfA && { pdfA: { conformant, oversized } }),
	};
}

/** The PDF only; see `exportDocumentPdfDetailed` for the per-page report. */
export async function exportDocumentPdf(
	doc: Document,
	model: VisioDocument,
	options: PdfExportOptions = {},
): Promise<Blob> {
	return (await exportDocumentPdfDetailed(doc, model, options)).blob;
}
