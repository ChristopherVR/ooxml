/**
 * Paste elements into another file than the one they were copied from.
 *
 * The clipboard of a viewer outlives the file it was filled from. An element names its picture,
 * chart or clip by ids that only its own file knows, so a copy remembers its deck, and a paste into
 * another one first turns the elements into elements of that deck. Within one deck a paste stays
 * what it was: at once, and sharing the parts of the original.
 *
 * Every binding pastes through {@link pasteCopiedElements}, for the plain paste and Paste Special.
 *
 * @module render/element-copy-source
 */
import type {
	AdoptedElements,
	ElementCopySource,
	LeftOutReason,
	PptxElement,
} from 'ooxml-core/pptx';

import type { CompatibilityWarningToast } from './compatibility-warning-toasts';

/** What a paste needs of the open file (a `PptxHandler`). */
export interface CopyDeck {
	copySource?(): ElementCopySource | undefined;
	ownsCopySource?(source: ElementCopySource): boolean;
	adoptElements?(
		elements: readonly PptxElement[],
		source: ElementCopySource,
		forAnyDeck?: boolean,
	): Promise<AdoptedElements>;
}

type OpenDeck = CopyDeck | null | undefined;

/** Kept beside the copied elements: these are cloned, compared and stored as plain data. */
const sources = new WeakMap<PptxElement, ElementCopySource>();

/** Remember that `elements`, the clones a copy puts on the clipboard, are from `deck`. */
export function noteCopySource(elements: readonly PptxElement[], deck: OpenDeck): void {
	const source = deck?.copySource?.();
	if (source) for (const element of elements) sources.set(element, source);
}

const LEFT_OUT_KEYS: Readonly<Record<LeftOutReason, string>> = {
	slideLink: 'pptx.paste.leftOut.slideLink',
	zoom: 'pptx.paste.leftOut.zoom',
	part: 'pptx.paste.leftOut.part',
	rebuilt: 'pptx.paste.leftOut.rebuilt',
	element: 'pptx.paste.leftOut.element',
};

export const isLeftOutReason = (value: unknown): value is LeftOutReason =>
	typeof value === 'string' && Object.hasOwn(LEFT_OUT_KEYS, value);

/** The notice after a paste that could not bring everything; `undefined` when it brought it all. */
export function pasteLeftOutToast(
	reasons: Iterable<LeftOutReason>,
): CompatibilityWarningToast | undefined {
	const parts = [...new Set(reasons)].map((reason) => ({ key: LEFT_OUT_KEYS[reason] }));
	if (parts.length === 0) return undefined;
	return {
		id: 'paste-left-out',
		code: 'PASTE_LEFT_OUT',
		severity: 'warning',
		messageKey: 'pptx.paste.leftOut.message',
		parts,
	};
}

const PASTE_FAILED: CompatibilityWarningToast = {
	id: 'paste-failed',
	code: 'PASTE_FAILED',
	severity: 'warning',
	messageKey: 'pptx.paste.failed',
};

export interface CopiedElementsHost {
	/** The elements on the clipboard now: the same objects until another copy. */
	elements(): readonly PptxElement[];
	deck(): OpenDeck;
	/** Put `elements` on the clipboard, which are the same content for the open deck. */
	replace(elements: readonly PptxElement[]): void;
	notify(toast: CompatibilityWarningToast): void;
	/** Insert clones of `elements` into the slide that is shown. */
	paste(elements: readonly PptxElement[]): void;
}

/** A second paste before the first one ended waits for the same elements. */
const adopting = new WeakMap<PptxElement, { deck: CopyDeck; result: Promise<AdoptedElements> }>();

const isSame = (a: readonly PptxElement[], b: readonly PptxElement[]): boolean =>
	a.length === b.length && a.every((element, index) => element === b[index]);

/**
 * Paste what is on the clipboard: at once, before this returns, when it is from the open deck;
 * otherwise as soon as it has become part of it. Nothing is pasted when it cannot, or when another
 * copy or file came between. The promise ends with the paste and never rejects for a bad copy.
 */
export async function pasteCopiedElements(host: CopiedElementsHost): Promise<void> {
	const elements = host.elements();
	const first = elements[0];
	if (!first) return;
	const source = sources.get(first);
	const deck = host.deck();
	if (!source || (deck && deck.ownsCopySource?.(source) !== false)) {
		host.paste(elements);
		return;
	}
	if (!deck?.adoptElements) return;
	let entry = adopting.get(first);
	if (entry?.deck !== deck) {
		entry = { deck, result: deck.adoptElements(elements, source) };
		adopting.set(first, entry);
	}
	const adopted = await entry.result.catch(() => undefined);
	if (host.deck() !== deck) return;
	if (!adopted) {
		adopting.delete(first);
		host.notify(PASTE_FAILED);
		return;
	}
	const { elements: own, leftOut } = adopted;
	const now = host.elements();
	if (isSame(now, elements)) {
		const toast = pasteLeftOutToast(leftOut);
		if (toast) host.notify(toast);
		if (own.length === 0) return;
		noteCopySource(own, deck);
		host.replace(own);
	} else if (!isSame(now, own)) return;
	host.paste(own);
}
