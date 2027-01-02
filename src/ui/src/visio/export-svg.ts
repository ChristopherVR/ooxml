import {
	getVisioPageLayers,
	type VisioDocument,
	type VisioPage,
	type VisioShape,
} from 'ooxml-core/visio';
import {
	compatibilityNotes,
	compatibilityText,
	type CompatibilityNote,
	visioOutputDocument,
	type VisioOutput,
	visioPatternShapes,
} from 'ooxml-core/visio/ui';
import { fontStackLength } from './font-stack';
import { picturePainter } from './picture-filter';
import { lastUniqueId, renderPage, svgElement } from './render-svg';
import { roundCoordinates } from './round-coordinates';
import { shareAttributes, shortenTransforms } from './share-attributes';
import { assertViewableDocument } from 'ooxml-core/visio/ui';
import {
	VisioGradientStopCounter,
	visioCompoundBudget,
	visioHidesMembers,
	visioShapeSvgBytes,
} from 'ooxml-core/visio/ui';
import type { RenderOptions } from './render-svg';

export const MAX_SVG_EXPORT_BYTES = 16 * 1024 * 1024;
export interface SvgExportOptions {
	/** UTF-8 output ceiling. May lower, but never raise, the 16 MiB safety limit. */
	maxBytes?: number;
	/**
	 * What the page is written for: `screen` (the default, also what Visio's own SVG holds) is what
	 * shows, `picture` leaves out what does not print, and `print` goes by the print flags alone.
	 */
	output?: VisioOutput;
	/**
	 * Of a page about to be drawn as a picture: the width of a pixel in inches, from 1e-6 to the size
	 * of the page. No solid line is thinner.
	 */
	hairline?: number;
	/**
	 * The least width of a line in an embedded metafile, in inches at the size it is shown, up to an
	 * inch. Default 0.25 pt; 0 keeps the widths the picture has, which can be too thin to see.
	 */
	pictureLineWidth?: number;
}
export interface SvgExportResult {
	readonly svg: string;
	readonly byteLength: number;
	readonly pageIndex: number;
	readonly pageName: string;
	/** Saved page dimensions in inches, independent of viewport zoom. */
	readonly width: number;
	readonly height: number;
	readonly diagnostics: CompatibilityNote[];
}
const APPROXIMATION =
	'Static SVG export is a rendered approximation, not an editable VSDX round-trip or a guarantee of Microsoft Visio fidelity. Fonts are not embedded.';
const INVALID_XML =
	'Invalid XML characters were replaced with the Unicode replacement character in the SVG export.';
const limitError = () =>
	new Error('This page exceeds the safe SVG export byte or amplification limit.');

/**
 * Export one page through the shared renderer, including its resolved backgrounds.
 * Requires a browser DOM at call time, never uploads, downloads or mutates viewer state.
 * Conservative preflight limits can reject a page whose eventual serialization would be smaller.
 */
export function exportPageSvg(
	model: VisioDocument,
	pageIndex = 0,
	options: SvgExportOptions = {},
): SvgExportResult {
	return writePageSvg(model, pageIndex, { ...options, compact: true });
}

/**
 * @internal `exportPageSvg` with a limit on how large the file may get with blurred, sharpened or
 * denoised pictures in place of the plain ones: `maxBytes` unless told, and 0 leaves them plain.
 * Metafiles with wider lines take no more than that either, and else are written as they are saved.
 */
export function writePageSvg(
	model: VisioDocument,
	pageIndex: number,
	options: PageSvgOptions = {},
	paintedBytes?: number,
): SvgExportResult {
	const maxBytes = options.maxBytes ?? MAX_SVG_EXPORT_BYTES;
	if (!Number.isSafeInteger(maxBytes) || maxBytes < 1 || maxBytes > MAX_SVG_EXPORT_BYTES)
		throw new Error('SVG maxBytes must be a positive integer no greater than 16 MiB.');
	assertViewableDocument(model);
	if (!Number.isSafeInteger(pageIndex) || pageIndex < 0 || pageIndex >= model.pages.length)
		throw new Error('The SVG export page index is out of range.');
	model = visioOutputDocument(model, [pageIndex], options.output ?? 'screen');
	const page = model.pages[pageIndex]!;
	// Keep drawing dimensions consistent even if host DOM/serializer hooks mutate the source.
	const { width, height } = page;
	const { hairline, pictureLineWidth } = options;
	if (
		pictureLineWidth !== undefined &&
		!(typeof pictureLineWidth === 'number' && pictureLineWidth >= 0 && pictureLineWidth <= 1)
	)
		throw new Error('SVG pictureLineWidth must be a number of inches from 0 to 1.');
	if (hairline !== undefined)
		// Not NaN either, nor a number given as text.
		if (typeof hairline !== 'number' || !(hairline >= 1e-6 && hairline <= Math.max(width, height)))
			throw new Error('SVG hairline must be a number of inches from 1e-6 to the size of the page.');
	const size = estimatePageSvgBytes(model, page, maxBytes);
	if (typeof document === 'undefined' || typeof XMLSerializer === 'undefined')
		throw new Error('SVG export requires a browser DOM and XMLSerializer.');
	model = picturePainter()?.paintedScene(model, pageIndex, size, paintedBytes ?? maxBytes) ?? model;
	let widened = false;
	const write = (limit: number, widenPictures: false | (() => void)) =>
		serializePage(model, pageIndex, { ...options, widenPictures }, limit);
	try {
		return write(paintedBytes || maxBytes, () => (widened = true));
	} catch (error) {
		if (!widened) throw error;
		// Not in the estimate: a metafile is written once for each width its lines need.
		return write(maxBytes, false);
	}
}

type PageOptions = NonNullable<Parameters<typeof writePageSvg>[2]>;
/** Draws the page and writes it as SVG of at most `maxBytes`. */
function serializePage(
	model: VisioDocument,
	pageIndex: number,
	options: PageOptions & Required<Pick<RenderOptions, 'widenPictures'>>,
	maxBytes: number,
): SvgExportResult {
	const page = model.pages[pageIndex]!;
	const { width, height } = page;
	const firstId = lastUniqueId();
	const { hairline, pictureLineWidth, widenPictures } = options;
	const rendered = renderPage(model, page, {
		static: true,
		hairline,
		pictureLineWidth,
		widenPictures,
	});
	try {
		const { svg } = rendered;
		if (options.compact) compactSvg(svg);
		svg.setAttribute('width', `${width}in`);
		svg.setAttribute('height', `${height}in`);
		// XML 1.0 cannot represent isolated surrogates or control characters. Keep all valid Unicode.
		let replaced = normalizeXmlTree(svg);
		const notes = compatibilityNotes(model.diagnostics, [APPROXIMATION, ...rendered.warnings]);
		const pageName = xmlText(page.name);
		for (const note of notes) {
			const message = xmlText(note.message);
			if (message !== note.message) replaced = true;
			note.message = message;
		}
		if (replaced) notes.push({ message: INVALID_XML, severity: 'warning', count: 1 });
		const description = svgElement('desc');
		description.textContent = notes.map(compatibilityText).join('\n');
		svg.insertBefore(description, svg.children[1] ?? null);
		const metadata = svgElement('metadata');
		metadata.textContent = JSON.stringify({
			format: 'visio-viewer-static-svg',
			page: {
				index: pageIndex,
				name: pageName,
				width,
				height,
				unit: 'in',
			},
			diagnostics: notes,
		});
		svg.append(metadata);
		// Count the DOM before allocating the serialized string, including escaped attribute values.
		assertSerializedBudget(svg, maxBytes);
		const output = settleIds(new XMLSerializer().serializeToString(svg), firstId);
		const byteLength = new TextEncoder().encode(output).byteLength;
		if (byteLength > maxBytes) throw limitError();
		return {
			svg: output,
			byteLength,
			pageIndex,
			pageName,
			width,
			height,
			diagnostics: notes,
		};
	} finally {
		rendered.dispose();
	}
}

/** What `writePageSvg` takes besides the options of a host. */
interface PageSvgOptions extends SvgExportOptions {
	/** Write what the shapes have in common once. The readers of a page in this library want it on each. */
	compact?: boolean;
}

/** @internal Makes the SVG of a page smaller without a change to what it shows. */
export function compactSvg(svg: SVGSVGElement): void {
	for (const child of svg.children)
		if (child.localName === 'g') {
			shareAttributes(child as SVGElement);
			shortenTransforms(child);
			roundCoordinates(svg, child as SVGElement);
		}
}

/**
 * The ids of a page count on from a random number, which keeps two pages in one document apart. In
 * a file they start with a digest of it instead, so that the same page gives the same file each time.
 */
function settleIds(svg: string, first: number): string {
	const count = lastUniqueId() - first;
	const number = (start: string) =>
		svg.replace(/(visio-[a-z-]{2,24}-)(\d{12})/g, (id, name: string, digits: string) => {
			const index = Number(digits) - first;
			return index > 0 && index <= count ? name + start + String(index).padStart(6, '0') : id;
		});
	const plain = number('');
	let digest = 0;
	for (let index = 0; index < plain.length; index++)
		digest = Math.imul(digest ^ plain.charCodeAt(index), 16777619) + 1;
	return number(String((digest >>> 0) % 1e6).padStart(6, '0'));
}

/** @internal Call only after canonical scene validation. Shared conservative allocation preflight. */
export function estimatePageSvgBytes(
	model: VisioDocument,
	page: VisioPage,
	maxBytes: number,
): number {
	let remaining = maxBytes;
	const reserve = (bytes: number) => {
		remaining -= bytes;
		if (remaining < 0) throw limitError();
	};
	reserve(8192 + page.name.length * 36);
	for (const note of model.diagnostics) reserve(384 + note.message.length * 36);
	const images = new Map<Uint8Array, Set<string>>();
	const stopCounter = new VisioGradientStopCounter();
	const strands = visioCompoundBudget();
	const stack: VisioShape[] = [];
	for (const layer of getVisioPageLayers(model, page.id)) stack.push(...layer.shapes);
	while (stack.length) {
		const shape = stack.pop()!;
		if (shape.hidden && visioHidesMembers(shape)) continue;
		stack.push(...shape.children);
		if (!shape.hidden)
			for (const pattern of visioPatternShapes(shape))
				reserve(visioShapeSvgBytes(pattern, images, fontStackLength, stopCounter, true, strands));
		reserve(visioShapeSvgBytes(shape, images, fontStackLength, stopCounter, false, strands));
	}
	return maxBytes - remaining;
}

function xmlText(value: string): string {
	return value.replace(
		/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF\uD800-\uDFFF]/gu,
		'\uFFFD',
	);
}
function normalizeXmlTree(root: Element): boolean {
	let replaced = false;
	const stack: Node[] = [root];
	while (stack.length) {
		const node = stack.pop()!;
		if (node.nodeType === 1)
			for (const attribute of Array.from((node as Element).attributes)) {
				const normalized = xmlText(attribute.value);
				if (normalized !== attribute.value) {
					replaced = true;
					attribute.value = normalized;
				}
			}
		else if (node.nodeType === 3) {
			const normalized = xmlText(node.nodeValue ?? '');
			if (normalized !== node.nodeValue) {
				replaced = true;
				node.nodeValue = normalized;
			}
		}
		stack.push(...node.childNodes);
	}
	return replaced;
}

/** An upper bound, without allocating a second escaped copy of large paths or data URLs. */
function assertSerializedBudget(root: Element, maxBytes: number): void {
	let bytes = 0;
	const add = (value: string) => {
		for (const point of value) {
			const code = point.codePointAt(0)!;
			bytes += /[&<>"'\t\n\r]/u.test(point)
				? 6
				: code < 0x80
					? 1
					: code < 0x800
						? 2
						: code < 0x10000
							? 3
							: 4;
			if (bytes > maxBytes) throw limitError();
		}
	};
	const stack: Node[] = [root];
	while (stack.length) {
		const node = stack.pop()!;
		if (node.nodeType === 1) {
			const element = node as Element;
			bytes += element.tagName.length * 2 + 5;
			for (const attribute of element.attributes) {
				bytes += attribute.name.length + 4;
				add(attribute.value);
			}
		} else if (node.nodeType === 3) add(node.nodeValue ?? '');
		if (bytes > maxBytes) throw limitError();
		stack.push(...node.childNodes);
	}
}
