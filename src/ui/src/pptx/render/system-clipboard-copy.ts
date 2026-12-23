/**
 * Copy shapes to the system clipboard as well as the viewer's own clipboard: PowerPoint offers
 * other applications a picture of the selection and its text, so a copied shape can be pasted
 * into a chat, a mail or an image editor. The viewer keeps its in-memory element snapshot for
 * pasting back into a deck. Other apps can receive PNG, plain text, HTML and RTF; a viewer in another
 * window can receive the elements themselves (`element-transfer.ts`).
 *
 * Best effort and quiet: a browser without the asynchronous Clipboard API, a denied permission
 * or a failed rendering never throws and never blocks the internal copy. Nothing is sent
 * anywhere; the image is rendered locally from the mounted slide.
 *
 * @module render/system-clipboard-copy
 */
import type { PptxElement } from 'ooxml-core/pptx';

import { findCanvasElementNode } from './canvas-element-node';
import {
	clipboardTextFormats,
	writeClipboardFormats,
	type ClipboardFormats,
} from './clipboard-text-formats';
import { signalElementsCopied } from './element-copy-signal';
import type { CopyDeck } from './element-copy-source';
import {
	ELEMENT_TRANSFER_ATTRIBUTE,
	ELEMENT_TRANSFER_FORMAT,
	packElements,
} from './element-transfer';
import { presentationClipboardPreview } from 'ooxml-core/pptx/ui';

/** What reached the system clipboard. */
export type SystemClipboardCopyStatus = 'image-and-text' | 'text' | 'unavailable' | 'failed';

/** The clipboard surface used (a test seam; defaults to `navigator.clipboard`). */
export interface SystemClipboardTarget {
	write?: (items: ClipboardItem[]) => Promise<void>;
	writeText?: (text: string) => Promise<void>;
}

interface ClipboardItemConstructor {
	new (items: Record<string, Blob | PromiseLike<Blob>>): ClipboardItem;
	supports?: (type: string) => boolean;
}

/** The plain text PowerPoint puts beside copied shapes: each shape's text, one per line. */
export function elementsClipboardText(elements: readonly PptxElement[]): string {
	return presentationClipboardPreview(elements);
}

/**
 * Write `text` and, when given, the PNG `image` (a promise, so the write starts inside the user
 * gesture while the picture renders) to the system clipboard. Falls back to text alone when the
 * image is unsupported or fails.
 */
export async function writeSystemClipboard(
	input: {
		text: string;
		image?: Promise<Blob | null>;
		elements?: readonly PptxElement[];
		/** The file the elements are of, to offer them to other windows with their parts. */
		deck?: CopyDeck | null | undefined;
	},
	target: SystemClipboardTarget | undefined = globalThis.navigator?.clipboard,
	Item: ClipboardItemConstructor | undefined = (
		globalThis as { ClipboardItem?: ClipboardItemConstructor }
	).ClipboardItem,
): Promise<SystemClipboardCopyStatus> {
	// A rejected image must not surface as an unhandled rejection when it is never awaited.
	input.image?.catch(() => null);
	if (!target) {
		return 'unavailable';
	}
	if (!Item || !target.write) {
		if (!input.text) return 'failed';
		if (!target.writeText) return 'unavailable';
		try {
			await target.writeText(input.text);
			return 'text';
		} catch {
			return 'failed';
		}
	}
	const image =
		input.image && (Item.supports?.('image/png') ?? true)
			? input.image.then((blob) => {
					if (!blob) throw new Error('The selection could not be rendered');
					return blob.type === 'image/png' ? blob : new Blob([blob], { type: 'image/png' });
				})
			: undefined;
	image?.catch(() => undefined);
	const packed =
		input.elements && Item.supports?.(ELEMENT_TRANSFER_FORMAT) === true
			? packElements(input.elements, input.deck)
			: undefined;
	if (!input.text && !image && !packed) return 'failed';
	const base: Record<string, Blob> = {};
	if (input.text) base['text/plain'] = new Blob([input.text], { type: 'text/plain' });
	const rich: ClipboardFormats =
		input.text && input.elements
			? clipboardTextFormats(
					Item,
					[input.elements],
					packed ? ELEMENT_TRANSFER_ATTRIBUTE : undefined,
				)
			: {};
	if (packed) rich[ELEMENT_TRANSFER_FORMAT] = packed;
	try {
		const copied = await writeClipboardFormats(
			(formats) => target.write!([new Item(formats)]),
			base,
			rich,
			image,
		);
		if (packed) signalElementsCopied();
		return copied ? 'image-and-text' : 'text';
	} catch {
		return 'failed';
	}
}

/** Renders one mounted element node to a PNG data URL (each binding's picture rasteriser). */
export type ElementNodeRasterizer = (
	node: HTMLElement,
	elementId: string,
) => Promise<string | null>;

async function dataUrlToBlob(dataUrl: string): Promise<Blob | null> {
	const match = /^data:image\/png;base64,(.*)$/s.exec(dataUrl);
	if (!match) {
		return null;
	}
	const binary = atob(match[1] ?? '');
	const bytes = new Uint8Array(binary.length);
	for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
	return new Blob([bytes], { type: 'image/png' });
}

function loadImage(doc: Document, src: string): Promise<HTMLImageElement> {
	return new Promise((resolve, reject) => {
		const image = doc.createElement('img');
		image.onload = () => resolve(image);
		image.onerror = () => reject(new Error('image'));
		image.src = src;
	});
}

/**
 * A PNG of the selected elements as they are drawn on the canvas: one rendering per element,
 * placed by its on-screen box into the selection's bounding box. `null` when nothing is mounted.
 */
export async function renderSelectionPng(
	doc: Document,
	elementIds: readonly string[],
	rasterize: ElementNodeRasterizer,
	scale = 2,
): Promise<Blob | null> {
	const found = elementIds.flatMap((id) => {
		const node = findCanvasElementNode(doc, id, { canvasOnly: true });
		return node ? [{ id, node }] : [];
	});
	const nodes = found.map((entry) => entry.node);
	const ids = found.map((entry) => entry.id);
	if (!nodes.length) {
		return null;
	}
	if (nodes.length === 1) {
		const url = await rasterize(nodes[0] as HTMLElement, ids[0] as string);
		return url ? dataUrlToBlob(url) : null;
	}
	const rects = nodes.map((node) => node.getBoundingClientRect());
	const left = Math.min(...rects.map((r) => r.left));
	const top = Math.min(...rects.map((r) => r.top));
	const width = Math.max(...rects.map((r) => r.right)) - left;
	const height = Math.max(...rects.map((r) => r.bottom)) - top;
	const canvas = doc.createElement('canvas');
	canvas.width = Math.max(1, Math.round(width * scale));
	canvas.height = Math.max(1, Math.round(height * scale));
	const context = canvas.getContext('2d');
	if (!context) {
		return null;
	}
	for (const [index, node] of nodes.entries()) {
		const url = await rasterize(node, ids[index] as string);
		const rect = rects[index] as DOMRect;
		if (!url) continue;
		const image = await loadImage(doc, url);
		context.drawImage(
			image,
			(rect.left - left) * scale,
			(rect.top - top) * scale,
			rect.width * scale,
			rect.height * scale,
		);
	}
	return new Promise((resolve) => canvas.toBlob((blob) => resolve(blob), 'image/png'));
}

/**
 * The system half of Copy for slide elements: their text and, when a rasteriser is given, a
 * picture of them. Call it from the copy command, after the internal snapshot is taken.
 */
export function copyElementsToSystemClipboard(input: {
	elements: readonly PptxElement[];
	doc?: Document;
	rasterize?: ElementNodeRasterizer;
	/** The open file, for a paste of the elements themselves in another window. */
	deck?: CopyDeck | null | undefined;
	target?: SystemClipboardTarget;
}): Promise<SystemClipboardCopyStatus> {
	const doc = input.doc ?? globalThis.document;
	const text = elementsClipboardText(input.elements);
	const image =
		doc && input.rasterize && input.elements.length
			? renderSelectionPng(
					doc,
					input.elements.map((element) => element.id),
					input.rasterize,
				).catch(() => null)
			: undefined;
	return writeSystemClipboard(
		{ text, elements: input.elements, deck: input.deck, ...(image ? { image } : {}) },
		'target' in input ? input.target : globalThis.navigator?.clipboard,
	);
}
