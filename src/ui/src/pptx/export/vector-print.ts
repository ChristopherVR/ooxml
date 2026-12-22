/**
 * The vector pages of a print job, shared by every binding.
 *
 * The slides are drawn by the core's deck SVG export with what the deck knows: its theme, table
 * styles, header and footer fields and pictures. A picture held at a `blob:` address of this page
 * is written into the document, which is printed in another window or frame. A slide the export
 * cannot draw in full is captured as a picture; the other slides stay vector.
 */
import { exportDeckSvg } from 'ooxml-core/pptx';
import type { PptxData, PptxElement, PptxSlide, SvgWarningKind } from 'ooxml-core/pptx';
import { SvgExporter, unpaintedFormatting } from 'ooxml-core/pptx/converter';

import { exportAbortError } from '../render/export-progress';
import { safeDataImageSrc } from './html-escape';
import { assembleVectorPrintJobDocument } from './print-job';
import type { PrintJobPlan, PrintJobSlideSize } from './print-job';
import { sharedPrintPictures } from './print-pictures';
import { notePicture, takeSlidePicture } from './slide-picture';
import type { PrintFailure, SlideCapture } from './slide-picture';
import { sanitizePixelDimension, sanitizeSlideSvg } from './svg-print';
import type { SafeSlideSvg } from './svg-print';

/** What drawing may take before the remaining slides are captured instead. */
const TIME_LIMIT_MS = 2 * 60_000;
/** The same for drawing inside the click, which holds up the page. */
const NOW_LIMIT_MS = 1500;
/** What the pages of one document may take together, captured ones included. */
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
	readonly capture?: SlideCapture | undefined;
	/** The translated note in place of a slide (number from 1); a lost slide is absent without it. */
	readonly failureLabel?: ((slideNumber: number, failure: PrintFailure) => string) | undefined;
	/** The size limit of the document in characters, for tests. */
	readonly maxCharacters?: number | undefined;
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
 * was drawn, or as a note that it could not be printed. A document that reaches its size limit ends
 * with a note that names the first slide left. When no slide could be printed, the error of the
 * last capture is thrown, or the answer is `undefined`. It awaits, so open the print window first.
 */
export async function vectorPrintDocument(
	plan: PrintJobPlan,
	title: string,
	deck: VectorPrintDeck,
	{
		onProgress,
		signal,
		capture,
		failureLabel,
		maxCharacters = MAX_CHARACTERS,
	}: VectorPrintRun = {},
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
	let room = maxCharacters;
	let printed = 0;
	let failure: unknown;
	const stopIfAborted = () => {
		if (signal?.aborted) throw exportAbortError();
	};

	const add = (page: SafeSlideSvg) => {
		room -= page.length;
		printed += 1;
		pages.push(page);
	};
	const note = (index: number, reason: PrintFailure) => {
		const text = failureLabel?.(index + 1, reason);
		console.warn(`[PowerPointViewer] Print: ${text ?? `slide ${index + 1} ${reason}`}`);
		const page = text && picturePage(notePicture(text, size), size);
		if (page) pages.push(page);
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
		let captured: SafeSlideSvg | undefined;
		if (!drawn?.complete && capture) {
			stopIfAborted();
			try {
				const picture = await takeSlidePicture(capture, index);
				captured = picture ? picturePage(picture, size) : undefined;
			} catch (error) {
				stopIfAborted();
				failure = error;
				warnFallback(error);
			}
		}
		const page = captured ?? drawn?.page;
		if (page && page.length <= room) {
			if (!captured) drawn?.keep();
			add(page);
		} else if (page || room <= 0) {
			note(index, 'tooLarge');
			printed += 1;
			break;
		} else {
			note(index, 'failed');
		}
	}
	stopIfAborted();
	onProgress?.(total, total);
	if (printed === 0 && failure !== undefined) throw failure;
	return printed > 0 && pages.length > 0
		? assembleVectorPrintJobDocument(plan, title, pages, size)
		: undefined;
}

/** Whether drawing without the deck leaves something plainer than the screen shows it. */
const drawnSimplified = (element: PptxElement) =>
	element.type === 'chart' ||
	element.type === 'table' ||
	('textSegments' in element && element.textSegments?.some((run) => run.fieldType) === true);

/**
 * The printable document of a `vector` plan without awaiting, for a host whose `openPrintWindow`
 * takes the finished document and has to run inside the click. It draws charts plainly and leaves
 * out the deck's table styles and fields. `undefined` when a slide cannot be drawn, lacks
 * something the screen shows, or takes the document past its size or time limit.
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
	let simplified = false;
	const deadline = Date.now() + NOW_LIMIT_MS;
	try {
		for (const index of plan.slideIndices) {
			if (Date.now() >= deadline) throw new Error('Drawing inside the click took too long.');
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
					simplified ||= drawnSimplified(element);
					if ('textSegments' in element && element.textSegments?.some((run) => run.equationXml))
						note('An equation could not be drawn.');
				},
			});
			const shared = pictures.share(svg);
			if (Date.now() >= deadline) missing ??= 'Drawing inside the click took too long.';
			const page = missing ? undefined : sanitizeSlideSvg(shared.svg, size.width, size.height);
			if (!page) throw new Error(missing ?? 'The slide was refused.');
			shared.keep();
			room -= page.length;
			pages.push(page);
		}
		if (simplified)
			console.warn(
				'[PowerPointViewer] openPrintWindow prints charts plainly, and tables and fields without their styles and current values. Pass openPendingPrint to print them in full.',
			);
		return assembleVectorPrintJobDocument(plan, title, pages, size);
	} catch (error) {
		warnFallback(error);
		return undefined;
	}
}
