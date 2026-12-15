import { declaredEntrySize } from '../../opc/zip-limits';
import { listBasicLibraries } from '../../vba/basic-library';
import { openBasicPackage } from '../../vba/basic-source';
import { decodeXmlBytesStrict } from '../../xml/decode-strict';
import { elements, named, parseXml } from '../../xml/index';
import { ODF, lengthPx } from '../../xml/odf';
import {
	assertPptxInputWithinLimits,
	assertPptxSlideCountWithinLimits,
	countPptxShapesWithinLimits,
	createPptxZipBombError,
	type PptxLoadLimits,
} from './core/load-limits';
import type { PptxSlide, TextPptxElement } from './types';

const MIB = 1024 * 1024;
function unsupported(): never {
	throw new Error(
		'Only OpenDocument presentations with simple, unambiguous text frames can be imported.',
	);
}

function title(node: Element, fallback: string, names: Set<string>): string {
	const name = node.getAttributeNS(ODF.draw, 'name') || fallback;
	const key = name.toLowerCase();
	if (!name.trim() || name.length > 255 || names.has(key)) unsupported();
	names.add(key);
	return name;
}

function geometry(frame: Element, name: 'x' | 'y' | 'width' | 'height'): number {
	const size = name === 'width' || name === 'height';
	const raw = frame.getAttributeNS(ODF.svg, name);
	const value = lengthPx(raw || (size ? undefined : '0'));
	if (value === undefined || (size && value <= 0)) unsupported();
	return value;
}

/** Structural elements can only contain child elements and whitespace.
 * A link or a bare text node cannot become an empty local text frame. */
function childrenOf(node: Element) {
	if (node.hasAttributeNS(ODF.xlink, 'href')) unsupported();
	for (let child = node.firstChild; child; child = child.nextSibling)
		if ((child.nodeType === 3 || child.nodeType === 4) && child.nodeValue?.trim()) unsupported();
	return elements(node);
}

/** A small allow-list preserves paragraph boundaries and the order used
 * by DrawPages.getByIndex. Never flatten unknown drawings into text. */
class TextReader {
	private remaining = 2_000_000;
	private readonly parts: string[] = [];
	private add(value: string) {
		this.remaining -= value.length;
		if (this.remaining < 0) throw new Error('Too much OpenDocument presentation text.');
		this.parts.push(value);
	}
	private inline(node: Element, depth = 0) {
		if (depth > 16 || node.hasAttributeNS(ODF.xlink, 'href')) unsupported();
		for (let item = node.firstChild; item; item = item.nextSibling) {
			if (item.nodeType === 3 || item.nodeType === 4) {
				this.add(item.nodeValue ?? '');
				continue;
			}
			if (item.nodeType === 8) continue;
			if (item.nodeType !== 1) unsupported();
			const child = item as Element;
			if (child.namespaceURI !== ODF.text) unsupported();
			if (child.localName === 'span') this.inline(child, depth + 1);
			else if (child.firstChild) unsupported();
			else if (child.localName === 'line-break') this.add('\n');
			else if (child.localName === 'tab') this.add('\t');
			else if (child.localName === 's') {
				const count = child.getAttributeNS(ODF.text, 'c') ?? '1';
				if (!/^[1-9]\d{0,3}$/.test(count)) unsupported();
				this.add(' '.repeat(Number(count)));
			} else unsupported();
		}
	}
	read(box: Element) {
		this.parts.length = 0;
		for (const [i, p] of childrenOf(box).entries()) {
			if (!named(p, 'p', ODF.text, false)) unsupported();
			if (i) this.add('\n');
			this.inline(p);
		}
		return this.parts.join('');
	}
}

// Impress keeps an empty title, subtitle or outline in the page's XShapes.
// Preserve its slot so DrawPages.getByIndex(i).getByIndex(j) still targets
// the same frame. Non-text placeholders and prompt text are ambiguous.
function frameText(frame: Element, box: Element, text: TextReader) {
	const role = frame.getAttributeNS(ODF.presentation, 'class');
	if (role != null && !['title', 'subtitle', 'outline'].includes(role)) unsupported();
	const placeholder = frame.getAttributeNS(ODF.presentation, 'placeholder');
	const value = text.read(box);
	if (placeholder === 'true') {
		if (!role || value !== '') unsupported();
	} else if (placeholder != null && placeholder !== 'false') unsupported();
	return value;
}

function page(node: Element, number: number, names: Set<string>, text: TextReader): PptxSlide {
	const shapes: TextPptxElement[] = [];
	const shapeNames = new Set<string>();
	let prior = -1;
	for (const frame of childrenOf(node)) {
		if (named(frame, 'notes', ODF.presentation, false)) continue;
		if (
			!named(frame, 'frame', ODF.draw, false) ||
			frame.hasAttributeNS(ODF.draw, 'transform') ||
			frame.hasAttributeNS(ODF.draw, 'copy-of')
		)
			unsupported();
		const order = Number(frame.getAttributeNS(ODF.draw, 'z-index') ?? shapes.length);
		if (!Number.isSafeInteger(order) || order <= prior) unsupported();
		prior = order;
		const children = childrenOf(frame);
		const box = children[0];
		if (
			children.length !== 1 ||
			!box ||
			!named(box, 'text-box', ODF.draw, false) ||
			box.hasAttributeNS(ODF.draw, 'chain-next-name')
		)
			unsupported();
		shapes.push({
			type: 'text',
			id: 'odp-' + number + '-' + shapes.length,
			name: title(frame, 'Text ' + (shapes.length + 1), shapeNames),
			x: geometry(frame, 'x'),
			y: geometry(frame, 'y'),
			width: geometry(frame, 'width'),
			height: geometry(frame, 'height'),
			text: frameText(frame, box, text),
		});
	}
	return {
		id: 'odp-' + number,
		rId: 'rIdOdp' + number,
		slideNumber: number,
		...(node.getAttributeNS(ODF.presentation, 'visibility') === 'hidden' ? { hidden: true } : {}),
		name: title(node, 'Slide ' + number, names),
		elements: shapes,
	};
}

function only(parent: Element, local: string) {
	const matches = elements(parent).filter((child) => named(child, local, ODF.office, false));
	if (matches.length !== 1) unsupported();
	return matches[0]!;
}

export async function readOdp(data: ArrayBuffer, limits: Required<PptxLoadLimits>) {
	const bounds = {
		maxInputBytes: Math.min(limits.maxInputBytes, 50 * MIB),
		maxSlides: Math.min(limits.maxSlides, 1024),
		maxShapes: Math.min(limits.maxShapes, 4096),
		maxEntries: Math.min(limits.maxEntries, 10_000),
		maxUncompressedBytes: Math.min(limits.maxUncompressedBytes, 100 * MIB),
	};
	assertPptxInputWithinLimits(data.byteLength, bounds);
	const bytes = new Uint8Array(data.slice(0));
	const { zip, type } = await openBasicPackage(bytes, 'presentation', {
		maxInputBytes: bounds.maxInputBytes,
		maxEntries: bounds.maxEntries,
		maxEntryBytes: bounds.maxUncompressedBytes,
		maxTotalBytes: bounds.maxUncompressedBytes,
		createError: createPptxZipBombError,
	});
	if (type !== 'application/vnd.oasis.opendocument.presentation') unsupported();
	const content = zip.file('content.xml');
	if (!content || declaredEntrySize(content) > 16 * MIB)
		throw new Error('Missing or oversized OpenDocument presentation content.');
	const root = parseXml(decodeXmlBytesStrict(await content.async('uint8array')), {
		label: 'OpenDocument presentation',
		limits: { maxNodes: 100_000 },
		warningsAsErrors: true,
	}).documentElement;
	if (!root || !named(root, 'document-content', ODF.office, false)) unsupported();
	const body = only(root, 'body');
	const deck = only(body, 'presentation');
	if (elements(body).length !== 1) unsupported();
	const text = new TextReader();
	const slides: PptxSlide[] = [];
	const names = new Set<string>();
	let shapes = 0;
	for (const child of childrenOf(deck)) {
		if (named(child, 'settings', ODF.presentation, false)) continue;
		if (!named(child, 'page', ODF.draw, false)) unsupported();
		assertPptxSlideCountWithinLimits(slides.length + 1, bounds);
		const slide = page(child, slides.length + 1, names, text);
		shapes = countPptxShapesWithinLimits(shapes, slide.elements, bounds);
		slides.push(slide);
	}
	if (!slides.length) unsupported();
	let basicSource: Uint8Array | undefined;
	if (zip.file('Basic/script-lc.xml')) {
		try {
			if ((await listBasicLibraries(zip, type)).length) basicSource = bytes;
		} catch {
			// An inaccessible catalog leaves the deck usable without Basic.
		}
	}
	return { slides, basicSource };
}
