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
	HostTableStyles,
	LeftOutReason,
	ParsedTableStyleMap,
	PptxElement,
	PptxSlide,
} from 'ooxml-core/pptx';

import { roomSpace } from './collaboration-sync';
import type { CompatibilityWarningToast } from './compatibility-warning-toasts';
import type { MasterViewTarget } from './master-view';
import { continueOwnCopy } from './newer-copy';

/** What a paste needs of the open file (a `PptxHandler`). */
export interface CopyDeck {
	copySource?(): ElementCopySource | undefined;
	ownsCopySource?(source: ElementCopySource): boolean;
	adoptElements?(
		elements: readonly PptxElement[],
		source: ElementCopySource,
		room?: ReturnType<typeof roomSpace>,
		styles?: HostTableStyles,
	): Promise<AdoptedElements>;
}

type OpenDeck = CopyDeck | null | undefined;

/** Kept beside the copied elements: these are cloned, compared and stored as plain data. */
const sources = new WeakMap<PptxElement, CopyOrigin>();

interface CopyOrigin {
	readonly source: ElementCopySource;
	readonly tableStyles: ParsedTableStyleMap | undefined;
	/** What stayed behind before the elements came here. */
	readonly leftOut?: readonly LeftOutReason[];
}

/**
 * Remember that `elements`, the clones a copy puts on the clipboard, are from `deck`, whose table
 * styles are `tableStyles` now.
 */
export function noteCopySource(
	elements: readonly PptxElement[],
	deck: OpenDeck,
	tableStyles?: ParsedTableStyleMap,
): void {
	const source = deck?.copySource?.();
	if (source) for (const element of elements) sources.set(element, { source, tableStyles });
}

/** The file that `element`, of a copy, is from. */
export const copySourceOf = (element: PptxElement): ElementCopySource | undefined =>
	sources.get(element)?.source;

/** Remember that `elements` came from another window, where `leftOut` stayed behind. */
export function noteTransfer(
	elements: readonly PptxElement[],
	source: ElementCopySource,
	leftOut: readonly LeftOutReason[],
): void {
	for (const element of elements) sources.set(element, { source, tableStyles: undefined, leftOut });
}

const LEFT_OUT_KEYS: Readonly<Record<LeftOutReason, string>> = {
	slideLink: 'pptx.paste.leftOut.slideLink',
	zoom: 'pptx.paste.leftOut.zoom',
	part: 'pptx.paste.leftOut.part',
	size: 'pptx.paste.leftOut.size',
	rebuilt: 'pptx.paste.leftOut.rebuilt',
	element: 'pptx.paste.leftOut.element',
	tableStyle: 'pptx.paste.leftOut.tableStyle',
};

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

/** The notice that the others in the room see a pasted table without its style. */
const STYLES_NOT_SHARED: CompatibilityWarningToast = {
	id: 'paste-styles-not-shared',
	code: 'PASTE_STYLES_NOT_SHARED',
	severity: 'warning',
	messageKey: 'pptx.paste.stylesNotShared',
};

/** Why a paste came to nothing (`pptx.paste.<reason>`). */
export type NotPastedReason =
	| 'failed'
	| 'slideGone'
	| 'stopped'
	| 'textClosed'
	| 'clipboardDenied'
	| 'clipboardEmpty'
	| 'clipboardNotHere';

/** The notice of a paste that came to nothing. */
export const notPasted = (reason: NotPastedReason): CompatibilityWarningToast => ({
	id: 'paste-failed',
	code: 'PASTE_FAILED',
	severity: 'warning',
	messageKey: `pptx.paste.${reason}`,
});

/** What a paste goes into: a slide, or with `layer` the template or master that is edited there. */
export interface PasteTarget {
	readonly slideId: string;
	/** Names what is edited instead of the slide itself. */
	readonly layer?: string | undefined;
}

/** The {@link PasteTarget.layer} for the open master view, or for editing a slide's template. */
export const pasteLayer = (
	master: MasterViewTarget | null | undefined,
	editsTemplate = false,
): string | undefined =>
	master
		? `${master.tab} ${master.masterIndex} ${master.layoutIndex}`
		: editsTemplate
			? 'template'
			: undefined;

export interface CopiedElementsHost {
	/** The elements on the clipboard now: the same objects until another copy. */
	elements(): readonly PptxElement[];
	deck(): OpenDeck;
	/** The slides of the open file. */
	slides(): readonly PptxSlide[];
	/** What is edited now; `undefined` while nothing can be. */
	target(): PasteTarget | undefined;
	/** Put `elements` on the clipboard, which are the same content for the open deck. */
	replace(elements: readonly PptxElement[]): void;
	notify(toast: CompatibilityWarningToast): void;
	/** The table styles of the open file as they are now. */
	tableStyles?(): ParsedTableStyleMap | undefined;
	/** The table styles of the open file have some that came with the elements, which are for the save too. */
	setTableStyles?(styles: ParsedTableStyleMap): void;
	/**
	 * Insert clones of `elements` into what is edited now, or into the slide `elsewhere`: a paste that
	 * took its time still goes to the slide it was made on.
	 */
	paste(elements: readonly PptxElement[], elsewhere?: string): void;
}

/** `slides` with `elements` on the slide `slideId`, for a paste that ends while another is shown. */
export const withElementsOnSlide = (
	slides: readonly PptxSlide[],
	slideId: string,
	elements: readonly PptxElement[],
): PptxSlide[] =>
	slides.map((slide) =>
		slide.id === slideId ? { ...slide, elements: [...slide.elements, ...elements] } : slide,
	);

interface Adoption {
	readonly deck: CopyDeck;
	readonly result: Promise<AdoptedElements | undefined>;
	/** What was left out has been said. */
	told?: true;
}

/** A second paste before the first one ended waits for the same elements. */
const adopting = new WeakMap<PptxElement, Adoption>();

const isSame = (a: readonly PptxElement[], b: readonly PptxElement[]): boolean =>
	a.length === b.length && a.every((element, index) => element === b[index]);

/** The copied elements as elements of the open deck; `undefined` when that one was closed. */
async function adoptFor(
	host: CopiedElementsHost,
	elements: readonly PptxElement[],
	origin: CopyOrigin,
): Promise<Adoption | undefined> {
	const first = elements[0]!;
	const deck = host.deck();
	if (!deck?.adoptElements) return undefined;
	const identity = deck.copySource?.();
	let entry = adopting.get(first);
	if (entry?.deck !== deck) {
		const result = deck
			.adoptElements(elements, origin.source, roomSpace(host.slides()), {
				source: origin.tableStyles,
				own: host.tableStyles?.(),
			})
			.catch(() => undefined);
		adopting.set(first, (entry = { deck, result }));
	}
	await entry.result;
	const now = host.deck();
	if (now === deck) return entry;
	// A save can open the same deck again: it goes on with that one.
	return identity && now?.ownsCopySource?.(identity) ? adoptFor(host, elements, origin) : undefined;
}

/**
 * Paste what is on the clipboard: at once, before this returns, when it is from the open deck;
 * otherwise as soon as it has become part of it, into `target`: what was edited when the paste was
 * made. A paste that comes to nothing says why. The promise ends with the paste and never rejects
 * for a bad copy.
 */
export async function pasteCopiedElements(
	host: CopiedElementsHost,
	target = host.target(),
): Promise<void> {
	const elements = host.elements();
	const first = elements[0];
	if (!first) return;
	const origin = sources.get(first);
	const open = host.deck();
	if (!origin || (open && open.ownsCopySource?.(origin.source) !== false)) {
		host.paste(elements);
		return;
	}
	if (!target) return;
	const adoption = await adoptFor(host, elements, origin);
	const now = host.target();
	if (!adoption || !now) {
		host.notify(notPasted('stopped'));
		return;
	}
	const { deck, result } = adoption;
	const adopted = await result;
	if (!adopted) {
		adopting.delete(first);
		host.notify(notPasted('failed'));
		return;
	}
	const isShown = now.slideId === target.slideId && now.layer === target.layer;
	const canGoElsewhere =
		target.layer === undefined && host.slides().some(({ id }) => id === target.slideId);
	if (!isShown && !canGoElsewhere) {
		host.notify(notPasted('slideGone'));
		return;
	}
	const { elements: own, leftOut, tableStyles } = adopted;
	if (!adoption.told) {
		adoption.told = true;
		const toast = pasteLeftOutToast([...(origin.leftOut ?? []), ...leftOut]);
		if (toast) host.notify(toast);
		if (tableStyles) {
			host.setTableStyles?.({ ...host.tableStyles?.(), ...tableStyles });
			// A room shares its slides; the table styles of a deck stay with whoever added them.
			if (roomSpace(host.slides())) host.notify(STYLES_NOT_SHARED);
		}
	}
	if (own.length === 0) return;
	// Another copy can have been made since; what was pasted before it is still what was meant.
	if (isSame(host.elements(), elements)) {
		noteCopySource(own, deck, host.tableStyles?.());
		continueOwnCopy(elements, own);
		host.replace(own);
	}
	if (isShown) host.paste(own);
	else host.paste(own, target.slideId);
}
