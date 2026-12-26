/**
 * Copied elements on the clipboard of the system, for a viewer in another window.
 *
 * They go there beside the text and the picture that other programs read, in a format of their own (a
 * web custom format, which Chromium browsers have). The core decides what may leave the page and what
 * may come in (`transferred-elements.ts`); it is loaded with the first copy or paste that needs it.
 * The host can switch this off (`disabledFeatures: ['copyBetweenWindows']`).
 *
 * @module render/element-transfer
 */
import type { PptxElement } from 'ooxml-core/pptx';

import type { ClipboardContents } from '../../files/clipboard-read';
import { ELEMENT_CLIPBOARD_MIME_TYPE } from './element-clipboard';
import { copySourceOf, noteTransfer } from './element-copy-source';
import { noteOwnCopy } from './newer-copy';

/** The clipboard format of copied elements. */
export const ELEMENT_TRANSFER_FORMAT = `web ${ELEMENT_CLIPBOARD_MIME_TYPE}`;
/** Marks the HTML of a copy that has the format as well: a paste event does not list it. */
export const ELEMENT_TRANSFER_ATTRIBUTE = 'data-office-elements';

/** More bytes than the text can have, which the core counts in characters. */
const MAX_TRANSFER_BYTES = 72 * 1024 * 1024;

const loadCore = () => import('ooxml-core/pptx/editor/render/transferred-elements');

/**
 * The copied `elements` as data for the clipboard; `undefined` when their file is not known. The data
 * is empty when they may not leave the page or are too large: a paste then takes the text or the
 * picture. It never rejects, since that would fail the whole copy.
 */
export function packForClipboard(elements: readonly PptxElement[]): Promise<Blob> | undefined {
	const source = elements[0] && copySourceOf(elements[0]);
	if (!source) return undefined;
	const type = ELEMENT_CLIPBOARD_MIME_TYPE;
	return loadCore()
		.then(({ packElements }) => packElements(elements, source))
		.catch(() => undefined)
		.then((text) => new Blob(text === undefined ? [] : [text], { type }));
}

const MARK = /data-office-copy="([\w-]{1,64})"/u;

/**
 * The elements on the clipboard, which also has `contents`, ready to be put on the clipboard of this
 * viewer; `undefined` when it holds none. The browser may ask the person whether the page may read
 * the clipboard. Never rejects.
 */
export async function takeTransferredElements(
	contents: ClipboardContents,
	clipboard: Pick<Clipboard, 'read'> | undefined = globalThis.navigator?.clipboard,
): Promise<PptxElement[] | undefined> {
	try {
		const items = (await clipboard?.read?.()) ?? [];
		const item = items.find(({ types }) => types.includes(ELEMENT_TRANSFER_FORMAT));
		const blob = await item?.getType(ELEMENT_TRANSFER_FORMAT);
		if (!blob || blob.size === 0 || blob.size > MAX_TRANSFER_BYTES) return undefined;
		const { readTransferredElements } = await loadCore();
		const found = readTransferredElements(await blob.text());
		if (!found) return undefined;
		const { elements, source, leftOut } = found;
		noteTransfer(elements, source, leftOut);
		const { picture, text } = contents;
		noteOwnCopy(elements, {
			mark: MARK.exec(contents.html ?? '')?.[1] ?? 'copy-unmarked',
			text: text ?? '',
			picture: picture && Promise.resolve(picture),
			written: picture ? 'image-and-text' : 'text',
		});
		return elements;
	} catch {
		// Not allowed, or changed since: the paste takes the text or the picture.
		return undefined;
	}
}
