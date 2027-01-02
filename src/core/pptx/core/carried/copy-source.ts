/**
 * Which open file copied elements belong to.
 *
 * The clipboard outlives the file it was filled from: another file can be opened in the same viewer
 * before the paste. A copy therefore records its deck and keeps the parts of that deck in reach. The
 * deck is known by an identity of the open package, never by a name: a package that was saved and
 * opened again by the editor goes on with it ({@link continueDeck}), a file opened by the user gets
 * a new one.
 *
 * @module core/carried/copy-source
 */
import type JSZip from 'jszip';
import type { Relationship } from '../../../opc/relationships';
import type { ChartDataBaseline } from '../core/runtime/chart-data-baseline';
import type { ParsedTableStyleMap, PptxElement } from '../types';
import { isCarriedPath, isCarrier } from './format';

/** Warning code of a save that had to leave out something a pasted element came with. */
export const CARRIED_PART_LEFT_OUT = 'SAVE_CARRIED_PART_LEFT_OUT';

/** The same for an object of a shared deck whose parts this person's file does not have. */
export const SHARED_PART_LEFT_OUT = 'SAVE_SHARED_PART_LEFT_OUT';

type PartTable = ReadonlyMap<string, Relationship>;

export interface PlacedParts {
	/** Name in the package by name among the carried parts. */
	readonly names: ReadonlyMap<string, string>;
	/** What the element field with the bytes of a part held then. */
	readonly fields: ReadonlyMap<string, unknown>;
}

/** What the package of an open deck does not hold about elements that came from other files. */
export interface DeckRecord {
	/**
	 * Relationships of placed elements, by the name `place.ts` gave their source. No slide has it,
	 * so the elements are bound to their own slide like any other copy.
	 */
	readonly carriers: Map<string, Map<string, Relationship>>;
	/**
	 * The parts each element was placed as, by its id and the digest of its text. In a shared room, and
	 * after an undo, the element comes with its text again.
	 */
	readonly placed: Map<string, PlacedParts>;
	/**
	 * By layout part, every id (`layout-chain.ts`) the layout had in a shared session: the one it came
	 * with or was first seen with, and those it got when it or its master was edited here.
	 */
	readonly layouts: Map<string, Set<string>>;
	/** What layouts from shared sessions were unpacked for this deck, which is limited in all. */
	readonly unpacked: { length: number; readonly entries: WeakSet<object> };
}

const decks = new WeakMap<JSZip, DeckRecord>();

/** The record of the deck in `zip`; the record itself is the identity of the deck. */
export function deckRecord(zip: JSZip): DeckRecord {
	let record = decks.get(zip);
	if (!record)
		decks.set(
			zip,
			(record = {
				carriers: new Map(),
				placed: new Map(),
				layouts: new Map(),
				unpacked: { length: 0, entries: new WeakSet() },
			}),
		);
	return record;
}

/** The deck in `previous` was saved and opened again as `next`: its parts have the same names. */
export function continueDeck(previous: JSZip, next: JSZip): void {
	const record = decks.get(previous);
	if (!record) return;
	decks.set(next, record);
	// One that came after the save is not in it, and a new layout can get its name.
	for (const part of record.layouts.keys()) if (!next.file(part)) record.layouts.delete(part);
}

/** Whether `element` came from another file and names nothing that is in `zip` yet. */
export function needsPlacing(element: PptxElement, zip: JSZip): boolean {
	const source = element.relationshipSourcePath;
	return (
		element.carriedParts !== undefined ||
		isCarriedPath(source) ||
		(source !== undefined && isCarrier(source) && !deckRecord(zip).carriers.has(source))
	);
}

/** {@link needsPlacing} for any element of a list, in groups too. */
export const anyNeedsPlacing = (elements: readonly PptxElement[], zip: JSZip): boolean =>
	elements.some(
		(element) =>
			needsPlacing(element, zip) ||
			(element.type === 'group' && anyNeedsPlacing(element.children, zip)),
	);

/** The deck some elements were copied from, as it was then. Hosts pass it on without reading it. */
export interface ElementCopySource {
	/** @internal */
	readonly deck: DeckRecord;
	/** @internal Entries are never changed, only replaced, so this is a snapshot of the package. */
	readonly files: Readonly<Record<string, JSZip.JSZipObject>>;
	/** @internal `packageFingerprint` of the file, as its slides have it. */
	readonly fingerprint?: string | undefined;
	/** @internal Relationship tables of deleted slides, whose elements can still be pasted. */
	readonly removed: ReadonlyMap<string, JSZip.JSZipObject>;
	/** @internal */
	readonly carriers: ReadonlyMap<string, PartTable>;
	/** @internal The parts shown by URLs of this page, which end with the deck. */
	readonly shown: ReadonlyMap<string, string>;
	/** @internal */
	readonly charts: ReadonlyMap<string, ChartDataBaseline>;
	/** @internal The table styles as they were read from the package. */
	readonly tableStyles?: ParsedTableStyleMap | undefined;
}

export interface CopySourceInput {
	readonly zip: JSZip;
	readonly fingerprint?: string | undefined;
	readonly removed: ReadonlyMap<string, JSZip.JSZipObject>;
	/** URL by picture part. */
	readonly pictures: ReadonlyMap<string, string | undefined>;
	readonly charts: ReadonlyMap<string, ChartDataBaseline>;
	/** @internal The table styles as they were read from the package. */
	readonly tableStyles?: ParsedTableStyleMap | undefined;
}

export function createCopySource(input: CopySourceInput): ElementCopySource {
	const deck = deckRecord(input.zip);
	const shown = new Map<string, string>();
	for (const [part, url] of input.pictures) if (url?.startsWith('blob:')) shown.set(url, part);
	return {
		deck,
		files: { ...input.zip.files },
		fingerprint: input.fingerprint,
		removed: input.removed,
		carriers: new Map(deck.carriers),
		shown,
		charts: new Map(input.charts),
		tableStyles: input.tableStyles,
	};
}
