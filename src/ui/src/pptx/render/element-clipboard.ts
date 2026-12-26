/**
 * element-clipboard.ts: framework-agnostic cut/copy/paste codec for slide
 * elements.
 *
 * Two layers, shared by every binding's clipboard handlers:
 *
 * 1. In-memory payload: {@link buildElementClipboardPayload} deep-clones the
 *    copied elements (so later edits never mutate the clipboard) and
 *    {@link cloneElementsForPaste} produces the pasted clones with fresh ids
 *    (template-prefix aware, see {@link makeCloneId}) and the standard
 *    {@link PASTE_OFFSET_PX} cascade offset.
 * 2. String codec: {@link serializeElementClipboard} /
 *    {@link deserializeElementClipboard} convert elements to/from a marked,
 *    versioned JSON string so bindings can round-trip elements through the
 *    system clipboard (or postMessage). Binary fields (e.g. an embedded chart
 *    workbook `Uint8Array`) are base64-tagged so they survive the round trip;
 *    unknown or foreign clipboard text is rejected with `null`.
 *
 * @module render/element-clipboard
 */
import type { PptxElement } from 'ooxml-core/pptx';
import {
	createEditorId,
	makeStoreAwareId,
	reassignDescendantIds,
	renewCopiedElementIds,
} from 'ooxml-core/pptx';

/** MIME type bindings should use when writing the payload as a custom clipboard format. */
export const ELEMENT_CLIPBOARD_MIME_TYPE = 'application/x-pptx-viewer-elements+json';

/** Marker identifying a serialized element-clipboard payload. */
export const ELEMENT_CLIPBOARD_MARKER = 'pptx-viewer/elements';

/** Current codec version; {@link deserializeElementClipboard} rejects others. */
export const ELEMENT_CLIPBOARD_VERSION = 1;

/** Standard paste/duplicate cascade offset in px (applied to both axes). */
export const PASTE_OFFSET_PX = 20;

/** In-memory clipboard payload stored when elements are copied or cut. */
export interface ElementClipboardPayload {
	/** Everything that was copied, in paint order; at least one. */
	elements: readonly PptxElement[];
	/** The first of {@link elements}, for hosts that show or handle one object. */
	element: PptxElement;
	isTemplate: boolean;
}

/** Decoded multi-element clipboard data produced by the string codec. */
export interface ElementClipboardData {
	elements: PptxElement[];
	isTemplate: boolean;
}

/** Options for {@link cloneElementForPaste} / {@link prepareElementsForPaste}. */
export interface PasteCloneOptions {
	/**
	 * Whether the clone is inserted into the template (master/layout) store, so
	 * its fresh id must keep a template prefix (see {@link makeCloneId}).
	 */
	intoTemplate?: boolean;
	/** Horizontal paste offset in px (default {@link PASTE_OFFSET_PX}). */
	offsetX?: number;
	/** Vertical paste offset in px (default {@link PASTE_OFFSET_PX}). */
	offsetY?: number;
}

/** Generate a unique element id (`el-<timestamp>-<random>`). */
export function generateElementId(): string {
	return createEditorId('el');
}

/**
 * Build the id for a pasted / duplicated clone so that it routes to the same
 * store it is inserted into.
 *
 * In edit-template mode the clone lands in the template store, so it must keep
 * a template (`master-` / `layout-`) prefix; otherwise later edits (which route
 * by id prefix) would target the wrong store and be lost. Outside template mode
 * a normal id is generated.
 *
 * This is core's `makeStoreAwareId` under the name the bindings already import.
 * The clipboard used to carry its own copy of the rule, so a paste and an
 * ungroup could drift apart in how they mint ids; both now mint the same way.
 */
export const makeCloneId = makeStoreAwareId;

/**
 * Re-id the DESCENDANTS of an already-cloned element, in place. Re-exported
 * from core (`utils/group-ops`), which owns the canonical implementation that
 * paste, duplicate and ungroup all share.
 *
 * Only the root of a pasted or promoted subtree used to be re-ided, which was
 * invisible while a group could hold nothing but leaves and is not once a group
 * can hold a group. Two things go wrong when the inside of a subtree keeps its
 * original ids:
 *
 * - **Paste duplicates them.** Element ids are written back out as
 *   `p:cNvPr/@id`, and an animation's `p:spTgt/@spid` then names two shapes at
 *   once, so the deck animates the wrong one. Selection, hit testing and
 *   collaboration reconcile are keyed by element id as well.
 * - **Ungroup strands them in the wrong store.** Edits route by id prefix
 *   (`master-` / `layout-` = the template store), so a promoted nested group
 *   whose descendants kept plain ids has its inside silently edited into the
 *   slide store and lost on save.
 */
export { reassignDescendantIds };

/**
 * `elements`, at least one, as the content of the clipboard. They are not cloned, as what is remembered
 * about a copy, such as its file, goes by the objects.
 */
export const clipboardPayloadOf = (elements: readonly PptxElement[]): ElementClipboardPayload => ({
	elements,
	element: elements[0]!,
	isTemplate: false,
});

/** `payload` with `elements`, at least one, as its content. */
export const withClipboardElements = (
	payload: ElementClipboardPayload,
	elements: readonly PptxElement[],
): ElementClipboardPayload => ({ ...payload, elements, element: elements[0]! });

/**
 * Snapshot what is copied or cut, one element or a list in paint order with at least one, into the
 * in-memory clipboard payload. Deep-clones so later canvas edits never mutate the clipboard content.
 */
export function buildElementClipboardPayload(
	copied: PptxElement | readonly PptxElement[],
	isTemplate: boolean,
): ElementClipboardPayload {
	const elements = [copied].flat().map((element) => structuredClone(element));
	return { elements, element: elements[0]!, isTemplate };
}

/**
 * Make `clones`, elements that were just cloned together, ready to insert: ids of their own (members
 * of groups too, all for the store of the original the clone is of) and the cascade offset. A
 * connector joins the clones of the shapes it was copied with. Changes the clones in place. `mintId`
 * gets the id of the original.
 */
export function placeClonedElements(
	clones: PptxElement[],
	options: PasteCloneOptions = {},
	mintId = (originalId: string): string => makeCloneId(options.intoTemplate ?? false, originalId),
): PptxElement[] {
	renewCopiedElementIds(clones, (_element, originalId) => mintId(originalId));
	for (const clone of clones) {
		clone.x += options.offsetX ?? PASTE_OFFSET_PX;
		clone.y += options.offsetY ?? PASTE_OFFSET_PX;
	}
	return clones;
}

/**
 * Produce the clones that one paste inserts: deep copies with fresh (template-prefix aware) ids and
 * the standard cascade offset applied, whose connectors stay with the shapes pasted along.
 */
export function cloneElementsForPaste(
	elements: readonly PptxElement[],
	options: PasteCloneOptions = {},
): PptxElement[] {
	return placeClonedElements(
		elements.map((element) => structuredClone(element)),
		options,
	);
}

/** {@link cloneElementsForPaste} for one element. */
export function cloneElementForPaste(
	element: PptxElement,
	options: PasteCloneOptions = {},
): PptxElement {
	return cloneElementsForPaste([element], options)[0];
}

/** Clone every element in decoded clipboard data for insertion (fresh ids + offset). */
export function prepareElementsForPaste(
	data: ElementClipboardData,
	options: PasteCloneOptions = {},
): PptxElement[] {
	return cloneElementsForPaste(data.elements, options);
}

/** Tag used to mark base64-encoded binary fields inside the JSON payload. */
const BINARY_TAG = '__pptxU8';

function uint8ToBase64(bytes: Uint8Array): string {
	let binary = '';
	for (let i = 0; i < bytes.length; i++) {
		binary += String.fromCharCode(bytes[i]);
	}
	return btoa(binary);
}

function base64ToUint8(base64: string): Uint8Array {
	const binary = atob(base64);
	const bytes = new Uint8Array(binary.length);
	for (let i = 0; i < binary.length; i++) {
		bytes[i] = binary.charCodeAt(i);
	}
	return bytes;
}

/**
 * Serialize elements to the marked, versioned JSON clipboard string.
 * `Uint8Array` fields anywhere in the element tree (embedded workbooks, raw
 * part bytes) are base64-tagged so they survive the text round trip.
 */
export function serializeElementClipboard(
	elements: PptxElement[],
	isTemplate: boolean = false,
): string {
	return JSON.stringify(
		{
			marker: ELEMENT_CLIPBOARD_MARKER,
			version: ELEMENT_CLIPBOARD_VERSION,
			isTemplate,
			elements,
		},
		(_key, value: unknown) => {
			if (value instanceof Uint8Array) {
				return { [BINARY_TAG]: uint8ToBase64(value) };
			}
			return value;
		},
	);
}

function isElementLike(value: unknown): value is PptxElement {
	if (typeof value !== 'object' || value === null) {
		return false;
	}
	const candidate = value as Record<string, unknown>;
	return (
		typeof candidate.id === 'string' &&
		typeof candidate.type === 'string' &&
		typeof candidate.x === 'number' &&
		typeof candidate.y === 'number' &&
		typeof candidate.width === 'number' &&
		typeof candidate.height === 'number'
	);
}

/**
 * Decode a clipboard string produced by {@link serializeElementClipboard}.
 * Returns `null` for anything else (foreign clipboard text, malformed JSON,
 * wrong marker/version, or structurally invalid elements), so callers can fall
 * back to their plain-text paste path.
 */
export function deserializeElementClipboard(text: string): ElementClipboardData | null {
	let parsed: unknown;
	try {
		parsed = JSON.parse(text, (_key, value: unknown) => {
			if (typeof value === 'object' && value !== null) {
				const tagged = (value as Record<string, unknown>)[BINARY_TAG];
				if (typeof tagged === 'string') {
					return base64ToUint8(tagged);
				}
			}
			return value;
		});
	} catch {
		return null;
	}
	if (typeof parsed !== 'object' || parsed === null) {
		return null;
	}
	const candidate = parsed as Record<string, unknown>;
	if (
		candidate.marker !== ELEMENT_CLIPBOARD_MARKER ||
		candidate.version !== ELEMENT_CLIPBOARD_VERSION ||
		!Array.isArray(candidate.elements) ||
		candidate.elements.length === 0 ||
		!candidate.elements.every(isElementLike)
	) {
		return null;
	}
	return {
		elements: candidate.elements,
		isTemplate: candidate.isTemplate === true,
	};
}
