/**
 * The work behind the Design Ideas pane: finished ideas for one slide, their pictures, and the
 * answer of a host's provider. Everything here runs on the device but {@link askDesignProvider}.
 *
 * @module designer/designer-ideas
 */
import { hasTextProperties } from 'ooxml-core/pptx';
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { exportDeckSvg } from 'ooxml-core/pptx/converter';
import {
	applyDesignIdea,
	designIdeasRequest,
	suggestDesigns,
	type DesignFamily,
	type DesignIdeasProvider,
	type DesignInput,
	type NoDesignReason,
} from 'ooxml-core/pptx/designer';

import { renderLocalSvg } from '../../form/local-svg';
import { loadOnDemand } from '../on-demand-loader';
import { generateElementId } from '../render/element-clipboard';
import { getImageSrc } from '../render/element-style';
import { SMARTART_COLORS_GALLERY } from '../render/ribbon-galleries/smartart-colors-gallery';
import { smartArtElementPatch } from '../render/ribbon-galleries/smartart-gallery-patch';
import { requireSmartArtBuiltinLayouts } from '../render/smartart-builtin-layouts';

/** An idea as the pane offers it: the slide's elements with it applied. */
export interface ShownIdea {
	id: string;
	family: DesignFamily;
	elements: PptxElement[];
}

export interface FoundIdeas {
	ideas: ShownIdea[];
	reason?: NoDesignReason | undefined;
}

/** A picture that takes longer to open than this counts by its size on the slide, ms. */
const PICTURE_WAIT_MS = 2_000;
/** A provider that says nothing for this long has failed, ms. */
const PROVIDER_WAIT_MS = 20_000;
/** Objects of a preview that are not drawn by then are left out, ms. */
const PREVIEW_TIME_MS = 1_000;
/** Longest side of a preview, px: the pane's width on a screen of twice the density. */
const PREVIEW_SIDE = 560;

type PixelSize = { width: number; height: number };

/** Runs `work`, and gives `undefined` when it fails, takes too long or `signal` ends it. */
async function within<T>(
	work: (signal: AbortSignal) => Promise<T>,
	limitMs: number,
	signal: AbortSignal,
): Promise<T | undefined> {
	const own = new AbortController();
	const stop = (): void => own.abort();
	const timer = setTimeout(stop, limitMs);
	signal.addEventListener('abort', stop, { once: true });
	if (signal.aborted) stop();
	try {
		return await Promise.race([
			work(own.signal),
			new Promise<undefined>((resolve) => {
				if (own.signal.aborted) resolve(undefined);
				own.signal.addEventListener('abort', () => resolve(undefined), { once: true });
			}),
		]);
	} catch {
		return undefined;
	} finally {
		clearTimeout(timer);
		signal.removeEventListener('abort', stop);
	}
}

/** Only pictures of the file itself: one on the network is never fetched for this. */
const isLocalSource = (source: string): boolean => /^(?:data|blob):/iu.test(source);

/** The size in pixels of every picture on the slide, by element id. */
export async function readPictureSizes(
	elements: readonly PptxElement[],
	signal: AbortSignal,
): Promise<ReadonlyMap<string, PixelSize>> {
	const sizes = new Map<string, PixelSize>();
	const read = async (element: PptxElement): Promise<void> => {
		const source = getImageSrc(element, new Map());
		// A drawing has no pixels, so it is never too small.
		if (!source || !isLocalSource(source) || /^data:image\/svg/iu.test(source)) return;
		const image = new Image();
		image.src = source;
		await within(() => image.decode(), PICTURE_WAIT_MS, signal);
		const { naturalWidth: width, naturalHeight: height } = image;
		if (width > 0 && height > 0) sizes.set(element.id, { width, height });
	};
	await Promise.all(elements.map(read));
	return sizes;
}

/** Room beside the words of a diagram's shape, in parts of their size. */
const LABEL_INSET = 0.2;

/** The font of the first words of `element`. */
const fontOf = (element: PptxElement | undefined): string | undefined =>
	element && hasTextProperties(element)
		? (element.textSegments?.find(({ text }) => text.trim())?.style.fontFamily ??
			element.textStyle?.fontFamily)
		: undefined;

/** A new diagram in the theme's first accent, as PowerPoint makes one, and in the list's font. */
function inDeckStyle(
	element: PptxElement,
	font: string | undefined,
	themeColorMap: Record<string, string> | undefined,
): PptxElement {
	if (element.type !== 'smartArt') return element;
	let diagram = element;
	const take = (result: ReturnType<typeof smartArtElementPatch>): void => {
		if (result) diagram = { ...diagram, ...(result.patch as Partial<typeof diagram>) };
	};
	if (font)
		take(smartArtElementPatch(diagram, { themeMinorFont: font, drawingShapes: [] }, themeColorMap));
	const colored = SMARTART_COLORS_GALLERY.apply('accent1_2', { element: diagram, themeColorMap });
	if (colored?.kind === 'element') take(colored);
	const data = diagram.smartArtData;
	if (!data?.drawingShapes) return diagram;
	const drawingShapes = data.drawingShapes.map((shape) => {
		if (!shape.text || shape.textFrameWidth !== undefined) return shape;
		// The words were sized for the whole shape; without a frame they would be drawn in less.
		const inset = Math.min((shape.fontSize ?? 0) * LABEL_INSET, shape.width / 4);
		return {
			...(font && { fontFamily: font }),
			...shape,
			textFrameX: shape.x + inset,
			textFrameY: shape.y,
			textFrameWidth: shape.width - inset * 2,
			textFrameHeight: shape.height,
		};
	});
	return { ...diagram, smartArtData: { ...data, drawingShapes } };
}

/** The ideas for `input`, ready to be put on the slide. `plans` are a provider's, in place of ours. */
export async function findDesignIdeas(
	input: DesignInput,
	signal: AbortSignal,
	plans?: unknown,
): Promise<FoundIdeas> {
	const { ideas, reason } = await suggestDesigns(input, {
		signal,
		...(plans !== undefined && { providerPlans: plans, hasOnlyProviderPlans: true }),
	});
	/** The layouts that show every line of a list; a provider can name any. */
	let offered: ReadonlySet<string> = new Set();
	let convert: Awaited<ReturnType<typeof loadOnDemand>>['convertTextToSmartArt'] | undefined;
	if (ideas.some(({ smartArt }) => smartArt)) {
		try {
			const [code, layouts] = await Promise.all([loadOnDemand(), requireSmartArtBuiltinLayouts()]);
			offered = new Set(layouts.listTextSmartArtLayouts().map((layout) => layout.id));
			convert = code.convertTextToSmartArt;
		} catch {
			// Offline, say: the ideas without a diagram are still good.
		}
	}
	const shown = ideas.flatMap((idea): ShownIdea[] => {
		const { id, family, smartArt } = idea;
		let elements = applyDesignIdea(idea, generateElementId);
		if (smartArt) {
			if (!offered.has(smartArt.layoutId)) return [];
			const list = elements.find((element) => element.id === smartArt.elementId);
			const result = list && convert?.(list, smartArt.layoutId, input.themeColorMap);
			if (result?.kind !== 'replaceElement') return [];
			const diagram = result.elements.map((element) =>
				inDeckStyle(element, fontOf(list), input.themeColorMap),
			);
			elements = elements.flatMap((element) => (element === list ? diagram : [element]));
		}
		return [{ id, family, elements }];
	});
	return { ideas: shown, reason: shown.length > 0 ? undefined : (reason ?? 'noFit') };
}

/** The plans of the host's provider; `undefined` when it failed or did not answer. */
export function askDesignProvider(
	provider: DesignIdeasProvider,
	input: DesignInput,
	signal: AbortSignal,
): Promise<unknown> {
	const request = designIdeasRequest(input);
	if (!request) return Promise.resolve([]);
	return within(
		async (own) => provider.suggest(request, { signal: own }),
		PROVIDER_WAIT_MS,
		signal,
	);
}

/** A picture of the slide with an idea on it, or `undefined` when it cannot be drawn. */
export async function renderDesignPreview(
	slide: PptxSlide,
	elements: readonly PptxElement[],
	{ width, height }: PixelSize,
	themeColorMap?: Record<string, string>,
): Promise<string | undefined> {
	try {
		const { svgs } = await exportDeckSvg(
			{
				slides: [{ ...slide, elements: [...elements] }],
				width,
				height,
				...(themeColorMap && { themeColorMap }),
			},
			{ includeHidden: true, timeLimitMs: PREVIEW_TIME_MS },
		);
		if (!svgs[0]) return undefined;
		const scale = Math.min(1, PREVIEW_SIDE / Math.max(width, height));
		const canvas = await renderLocalSvg(
			document,
			svgs[0],
			Math.max(1, Math.round(width * scale)),
			Math.max(1, Math.round(height * scale)),
		);
		return canvas.toDataURL('image/png');
	} catch {
		return undefined;
	}
}
