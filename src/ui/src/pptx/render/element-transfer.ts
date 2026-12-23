/**
 * Copied elements on the clipboard of the system, for a viewer in another window.
 *
 * They go there beside the text and the picture other programs read, in a format of their own
 * (a web custom format, which Chromium browsers have), with every part they need. The reader takes
 * nothing of it for granted: size and count are bounded here, the elements are checked by
 * `acceptTransferredElements`.
 *
 * @module render/element-transfer
 */
import { cloneElement } from 'ooxml-core/pptx';
import type { LeftOutReason, PptxElement } from 'ooxml-core/pptx';

import type { CompatibilityWarningToast } from './compatibility-warning-toasts';
import {
	deserializeElementClipboard,
	ELEMENT_CLIPBOARD_MIME_TYPE,
	prepareElementsForPaste,
	serializeElementClipboard,
} from './element-clipboard';
import { wereElementsCopied } from './element-copy-signal';
import { isLeftOutReason, pasteLeftOutToast, type CopyDeck } from './element-copy-source';

/** The clipboard format of copied elements. */
export const ELEMENT_TRANSFER_FORMAT = `web ${ELEMENT_CLIPBOARD_MIME_TYPE}`;
/** Marks the HTML of a copy that has the format as well: a paste event does not list it. */
export const ELEMENT_TRANSFER_ATTRIBUTE = 'data-ooxml-elements';

const MAX_TRANSFER_BYTES = 32 * 1024 * 1024;

/**
 * The elements as data for the clipboard, or `undefined` when `deck` cannot give them. The data is
 * empty when it would be too large; a paste then takes the text or the picture. It never rejects,
 * since that would fail the whole copy.
 */
export function packElements(
	elements: readonly PptxElement[],
	deck: CopyDeck | null | undefined,
): Promise<Blob> | undefined {
	const source = deck?.copySource?.();
	if (!source || !deck?.adoptElements || elements.length === 0) return undefined;
	const pack = async (text: Promise<string>): Promise<Blob> => {
		const type = ELEMENT_CLIPBOARD_MIME_TYPE;
		const blob = new Blob([await text.catch(() => '')], { type });
		return blob.size > MAX_TRANSFER_BYTES ? new Blob([], { type }) : blob;
	};
	// The slide can change while the parts are read.
	const copies = elements.map((element) => cloneElement(element));
	return pack(
		deck
			.adoptElements(copies, source, true)
			.then(({ elements: own, leftOut }) =>
				own.length > 0 ? serializeElementClipboard(own, false, leftOut) : '',
			),
	);
}

/** Elements to insert, with what the person should know about them. */
export interface TransferredElements {
	readonly elements: PptxElement[];
	readonly notice?: CompatibilityWarningToast | undefined;
}

/** Whether a paste of `html`, or of a picture alone, may be a copy of elements. */
export async function mayHoldElements(html: string, pictureOnly: boolean): Promise<boolean> {
	if (html.includes(ELEMENT_TRANSFER_ATTRIBUTE)) return true;
	if (!pictureOnly) return false;
	if (wereElementsCopied()) return true;
	try {
		// Not a name every browser knows, nor TypeScript.
		const name = 'clipboard-read' as PermissionName;
		return (await navigator.permissions.query({ name })).state === 'granted';
	} catch {
		return false;
	}
}

/** The elements on the clipboard, ready to insert; `undefined` when it holds none. */
export async function readTransferredElements(
	clipboard: Pick<Clipboard, 'read'> | undefined = globalThis.navigator?.clipboard,
): Promise<TransferredElements | undefined> {
	try {
		const items = (await clipboard?.read?.()) ?? [];
		const item = items.find(({ types }) => types.includes(ELEMENT_TRANSFER_FORMAT));
		const blob = await item?.getType(ELEMENT_TRANSFER_FORMAT);
		if (!blob || blob.size === 0 || blob.size > MAX_TRANSFER_BYTES) return undefined;
		const data = deserializeElementClipboard(await blob.text());
		if (!data) return undefined;
		const { acceptTransferredElements } =
			await import('ooxml-core/pptx/editor/render/transferred-elements');
		const accepted = acceptTransferredElements(data.elements);
		if (!accepted) return undefined;
		const reasons: LeftOutReason[] = (data.leftOut ?? []).filter(isLeftOutReason);
		if (accepted.dropped) reasons.push('part');
		return {
			elements: prepareElementsForPaste({ elements: accepted.elements, isTemplate: false }),
			notice: pasteLeftOutToast(reasons),
		};
	} catch {
		// No permission, or not what it says: the paste takes the text or the picture.
		return undefined;
	}
}
