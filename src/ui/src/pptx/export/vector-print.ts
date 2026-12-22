/**
 * The vector pages of a print job, shared by every binding.
 *
 * The slides are drawn by the core's deck SVG export with what the deck knows: its theme, table
 * styles, header and footer fields and pictures. A picture held at a `blob:` address of this page
 * is written into the document, which is printed in another window or frame. A slide the export
 * cannot draw in full is captured as a picture; the other slides stay vector.
 */
import { exportDeckSvg } from 'ooxml-core/pptx';
import type { PptxData, PptxSlide, SvgWarningKind } from 'ooxml-core/pptx';
import { SvgExporter, unpaintedFormatting } from 'ooxml-core/pptx/converter';

import { exportAbortError } from '../render/export-progress';
import { safeDataImageSrc } from './html-escape';
import { assembleVectorPrintJobDocument } from './print-job';
import type { PrintJobPlan, PrintJobSlideSize } from './print-job';
import { sharedPrintPictures } from './print-pictures';
import { sanitizePixelDimension, sanitizeSlideSvg } from './svg-print';
import type { SafeSlideSvg } from './svg-print';

/** What drawing may take before the remaining slides are captured instead. */
const TIME_LIMIT_MS = 2 * 60_000;
/** The same for drawing inside the click, which holds up the page. */
const NOW_LIMIT_MS = 4000;
const MAX_CHARACTERS = 64 * 1024 * 1024;
const MAX_SLIDE_ELEMENTS = 200_000;

type DeckParts = Pick<
	PptxData,
	| 'theme'
	| 'themeColorMap'
	| 'tableStyleMap'
	| 'headerFooter'
	| 'customProperties'
	| 'firstSlideNumber'
>;

/** The parts of the deck that slides are drawn with; what the binding does not know is left out. */
export type VectorPrintContext = {
	readonly [Part in keyof DeckParts]?: DeckParts[Part] | undefined;
};

export interface VectorPrintDeck extends VectorPrintContext {
	/** The complete slides, in deck order (see `PrintJobDeck.slides`). */
	readonly slides: readonly PptxSlide[];
	readonly size: PrintJobSlideSize;
}

export interface VectorPrintRun {
	/** `(slides done, slides to print)`. */
	readonly onProgress?: ((current: number, total: number) => void) | undefined;
	/** Looked at before each slide and capture; an abort rejects with the shared `AbortError`. */
	readonly signal?: AbortSignal | undefined;
	/** A slide as a `data:image/...` URL, for one that cannot be drawn in full. */
	readonly capture?: ((slideIndex: number) => Promise<string | null | undefined>) | undefined;
}

/** Lets the page paint and hear a Cancel or a closed window between two slides. */
export const pauseBetweenSlides = () =>
	new Promise<void>((resolve) => {
		setTimeout(resolve, 0);
	});

const warnFallback = (reason: unknown) =>
	console.warn('[PowerPointViewer] SVG print failed, falling back to raster:', reason);

/** A captured slide as a page of the same document as the drawn ones. */
function picturePage(dataUrl: string, size: PrintJobSlideSize): SafeSlideSvg | undefined {
	const width = sanitizePixelDimension(size.width);
	const height = sanitizePixelDimension(size.height);
	return sanitizeSlideSvg(
		`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" width="${width}" height="${height}"><image width="${width}" height="${height}" href="${safeDataImageSrc(dataUrl)}"/></svg>`,
		width,
		height,
	);
}

/**
 * The printable document of a `vector` plan. A slide that the export cannot draw, or draws with
 * something missing that the screen shows, is captured; without a capture it prints as far as it
 * was drawn, and is absent when nothing was. `undefined` when no slide could be printed. It
 * awaits, so open the print window first.
 */
export async function vectorPrintDocument(
	plan: PrintJobPlan,
	title: string,
	deck: VectorPrintDeck,
	{ onProgress, signal, capture }: VectorPrintRun = {},
): Promise<string | undefined> {
	const { slides, size, ...context } = deck;
	const data = {
		...context,
		slides: [...slides],
		width: size.width,
		height: size.height,
	} as PptxData;
	const total = plan.slideIndices.length;
	const deadline = Date.now() + TIME_LIMIT_MS;
	const now = new Date();
	const pictures = sharedPrintPictures();
	const pages: SafeSlideSvg[] = [];
	let room = MAX_CHARACTERS;
	const stopIfAborted = () => {
		if (signal?.aborted) throw exportAbortError();
	};

	/** The slide as SVG, whether it is all there, and how to keep the pictures it brings. */
	const draw = async (index: number) => {
		const timeLimitMs = deadline - Date.now();
		if (timeLimitMs <= 0 || room <= 0) return undefined;
		try {
			const { svgs, warnings } = await exportDeckSvg(data, {
				slideIndices: [index],
				includeHidden: true,
				now,
				timeLimitMs,
				limits: { characters: room },
			});
			const shared = pictures.share(svgs[0] ?? '');
			const page = sanitizeSlideSvg(shared.svg, size.width, size.height);
			const missing = warnings.find(({ kind }) => kind === 'missing');
			if (!page || missing) warnFallback(missing?.message ?? 'The slide was refused.');
			return page && { page, complete: !missing, keep: shared.keep };
		} catch (error) {
			warnFallback(error);
			return undefined;
		}
	};

	for (const [position, index] of plan.slideIndices.entries()) {
		stopIfAborted();
		onProgress?.(position, total);
		await pauseBetweenSlides();
		stopIfAborted();
		const drawn = await draw(index);
		if (!drawn?.complete && capture) {
			stopIfAborted();
			let dataUrl: string | null | undefined;
			try {
				dataUrl = await capture(index);
			} catch (error) {
				stopIfAborted();
				if (!drawn) throw error;
				warnFallback(error);
			}
			const page = dataUrl ? picturePage(dataUrl, size) : undefined;
			if (page) {
				pages.push(page);
				continue;
			}
		}
		if (drawn) {
			drawn.keep();
			room -= drawn.page.length;
			pages.push(drawn.page);
		}
	}
	stopIfAborted();
	onProgress?.(total, total);
	return pages.length > 0 ? assembleVectorPrintJobDocument(plan, title, pages, size) : undefined;
}

/**
 * The printable document of a `vector` plan without awaiting, for a host whose `openPrintWindow`
 * takes the finished document and has to run inside the click. It draws charts plainly and leaves
 * out the deck's table styles and fields. `undefined` when a slide cannot be drawn, lacks
 * something the screen shows, or takes the document past its size limit.
 */
export function vectorPrintDocumentNow(
	plan: PrintJobPlan,
	title: string,
	{ slides, size, theme, themeColorMap }: VectorPrintDeck,
): string | undefined {
	const font = theme?.fontScheme?.minorFont?.latin;
	const link = theme?.colorScheme?.hlink ?? themeColorMap?.hlink;
	const pictures = sharedPrintPictures();
	const pages: SafeSlideSvg[] = [];
	let room = MAX_CHARACTERS;
	const deadline = Date.now() + NOW_LIMIT_MS;
	try {
		for (const index of plan.slideIndices) {
			let missing: string | undefined;
			const note = (message: string, kind: SvgWarningKind = 'missing') => {
				if (kind === 'missing') missing ??= message;
			};
			const svg = SvgExporter.exportSlide(slides[index] as PptxSlide, size.width, size.height, {
				idNamespace: index,
				...(font && { defaultFontFamily: font }),
				...(link && { hyperlinkColor: link }),
				limits: { elements: MAX_SLIDE_ELEMENTS, characters: room },
				outOfTime: () => Date.now() >= deadline,
				onUnpainted: note,
				onPlaceholder: (type) => note(`A placeholder stands in for an object (${type}).`),
				onElement: (element) => {
					for (const { message, kind } of unpaintedFormatting(element)) note(message, kind);
					if ('textSegments' in element && element.textSegments?.some((run) => run.equationXml))
						note('An equation could not be drawn.');
				},
			});
			const shared = pictures.share(svg);
			const page = missing ? undefined : sanitizeSlideSvg(shared.svg, size.width, size.height);
			if (!page) throw new Error(missing ?? 'The slide was refused.');
			shared.keep();
			room -= page.length;
			pages.push(page);
		}
		return assembleVectorPrintJobDocument(plan, title, pages, size);
	} catch (error) {
		warnFallback(error);
		return undefined;
	}
}
