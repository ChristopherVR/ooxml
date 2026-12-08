import {
	convertMetafilePicture,
	stripEmfPngPadding,
	type MetafileSvgImages,
} from '../../drawingml/metafile-picture';
import { decodeBase64 } from '../../digest';
import {
	collectSvgImages,
	descendantElements,
	drawSvgSubtree,
	parseSvgMarkup,
	PdfFallback,
	PdfVectorPage,
	type PdfFontSet,
	type PdfImageResource,
} from '../../pdf/write';

/** What an EMF or WMF picture needs to be drawn into a slide. */
export interface PptxPdfMetafileContext {
	/** Pictures of the slide SVG, by href; the metafile's own pictures are added to it. */
	images: Map<string, PdfImageResource>;
	fonts?: PdfFontSet;
	/** Font files the raster replay may draw text with. */
	fontFiles?: readonly Uint8Array[];
	/** Decodes a raster picture the metafile embeds. */
	decode: (bytes: Uint8Array) => Promise<PdfImageResource | undefined>;
	/** A number unique in the export, for the ids of the metafile's SVG. */
	nextId: () => number;
}

/** PowerPoint keeps metafiles as vectors; a raster replay gets twice the drawn size. */
const RASTER_SCALE = 2;
const DATA_URL = /^data:([\w.+-]+\/[\w.+-]+)?(?:;[\w-]+=[^;,]*)*;base64,/;

/**
 * Replays an EMF or WMF picture for the PDF: the converter's SVG when every part of it can be
 * written as vectors, otherwise the picture's pixels. Undefined when it cannot be read.
 */
export async function prepareMetafilePicture(
	bytes: Uint8Array,
	size: { width: number; height: number },
	context: PptxPdfMetafileContext,
): Promise<{ svg: Element } | { image: PdfImageResource } | undefined> {
	const result = await convertMetafilePicture(bytes, {
		width: Math.max(1, size.width) * RASTER_SCALE,
		height: Math.max(1, size.height) * RASTER_SCALE,
		...(context.fontFiles && { fonts: context.fontFiles }),
		idPrefix: `pptx-metafile-${context.nextId()}-`,
		vector: (markup, { pathClips, images }) => vectorMetafile(markup, pathClips, context, images),
	});
	if (!result) return undefined;
	if ('vector' in result) return { svg: result.vector };
	const { width, height, rgba } = result.raster;
	const pixels = width * height;
	const data = new Uint8Array(pixels * 3);
	const alpha = new Uint8Array(pixels);
	let translucent = false;
	for (let pixel = 0; pixel < pixels; pixel++) {
		data[pixel * 3] = rgba[pixel * 4]!;
		data[pixel * 3 + 1] = rgba[pixel * 4 + 1]!;
		data[pixel * 3 + 2] = rgba[pixel * 4 + 2]!;
		alpha[pixel] = rgba[pixel * 4 + 3]!;
		if (alpha[pixel] !== 255) translucent = true;
	}
	return { image: { width, height, data, ...(translucent ? { alpha: { data: alpha } } : {}) } };
}

async function vectorMetafile(
	markup: string,
	pathClips: boolean,
	context: PptxPdfMetafileContext,
	embedded?: MetafileSvgImages,
): Promise<Element | undefined> {
	const svg = await parseSvgMarkup(markup);
	if (!svg) return undefined;
	for (const node of [svg, ...descendantElements(svg)])
		if (node.hasAttribute('font-family'))
			node.setAttribute('font-family', firstFamily(node.getAttribute('font-family')!));
	for (const href of collectSvgImages(svg)) {
		if (context.images.has(href)) continue;
		const resource = embedded?.get(href);
		const match = resource ? null : DATA_URL.exec(href);
		const decoded = match && decodeBase64(href.slice(match[0].length));
		const bytes = resource?.bytes ?? (decoded && stripEmfPngPadding(decoded, match?.[1] ?? ''));
		const image = bytes && (await context.decode(bytes));
		if (image) context.images.set(href, image);
	}
	try {
		// Complex metafile clips can depend on raster operations the vector replay approximates.
		// Reject them before any of the drawing reaches a page.
		drawSvgSubtree(new PdfVectorPage(10, 10), svg, context.images, context.fonts, 1, pathClips);
	} catch (error) {
		if (error instanceof PdfFallback) return undefined;
		throw error;
	}
	return svg;
}

/** The first family of a CSS font stack, unquoted: the name supplied fonts are matched by. */
function firstFamily(stack: string): string {
	return (stack.split(',')[0] ?? '').trim().replace(/^(['"])(.*)\1$/, '$2');
}

/**
 * Replaces each `<image>` of the slide SVG that shows a prepared metafile by the metafile's
 * drawing, stretched over the picture's box like the picture.
 */
export function inlineMetafiles(svg: Element, metafiles: ReadonlyMap<string, Element>): void {
	if (!metafiles.size) return;
	for (const node of descendantElements(svg)) {
		if (node.localName !== 'image') continue;
		const href = node.getAttribute('href') ?? node.getAttribute('xlink:href');
		const drawing = href ? metafiles.get(href) : undefined;
		if (!drawing || !node.parentNode) continue;
		const nested = drawing.cloneNode(true) as Element;
		if (!nested.hasAttribute('viewBox')) {
			const width = Number.parseFloat(drawing.getAttribute('width') ?? '');
			const height = Number.parseFloat(drawing.getAttribute('height') ?? '');
			if (!(width > 0 && height > 0)) continue;
			nested.setAttribute('viewBox', `0 0 ${width} ${height}`);
		}
		nested.removeAttribute('style');
		for (const name of ['x', 'y', 'width', 'height', 'opacity', 'transform', 'clip-path']) {
			const value = node.getAttribute(name);
			if (value === null) nested.removeAttribute(name);
			else nested.setAttribute(name, value);
		}
		if (!nested.hasAttribute('x')) nested.setAttribute('x', '0');
		if (!nested.hasAttribute('y')) nested.setAttribute('y', '0');
		nested.setAttribute('preserveAspectRatio', 'none');
		node.parentNode.replaceChild(nested, node);
	}
}
