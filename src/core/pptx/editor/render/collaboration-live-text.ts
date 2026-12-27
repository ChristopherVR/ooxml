/**
 * collaboration-live-text.ts: the text an open editor has already written to the room.
 *
 * Typing reaches the room as it happens, before the editor's own slides have it. When a room change
 * is merged into those slides, the typing is in both and must be there once. Comparing the words
 * cannot tell that from a collaborator who typed the same letters beside them, so the live writers
 * note what they wrote. A note lasts until the editor's baseline includes it.
 */
import type { PptxSlide, TextSegment } from '../../index';
import type { DeltaOp } from './collaboration-text-codec';
import { decodeDelta } from './collaboration-text-codec';
import { sharedTextsOf } from './collaboration-shared-texts';

type Notes = Map<string, readonly DeltaOp[]>;

const notesOf = new WeakMap<object, Notes>();
/** The notes that were open when a room's slides were read. */
const readWith = new WeakMap<readonly PptxSlide[], { notes: Notes; seen: Notes }>();

const keyOf = (slideId: string | undefined, elementId: string): string =>
	JSON.stringify([slideId ?? null, elementId]);

/** The room's text of an element right after this page wrote into it. */
export function noteLiveText(
	doc: object,
	slideId: string | undefined,
	elementId: string,
	delta: readonly DeltaOp[],
): void {
	let notes = notesOf.get(doc);
	if (!notes) {
		notesOf.set(doc, (notes = new Map()));
	}
	notes.set(keyOf(slideId, elementId), delta);
	sharedTextsOf(doc)?.note(true);
}

/** The whole deck was written: the baseline now has every live text. */
export function forgetLiveText(doc: object): void {
	notesOf.get(doc)?.clear();
}

/** Keep the notes open now with the slides just read from `doc`. */
export function rememberLiveText(doc: object, slides: readonly PptxSlide[]): void {
	const notes = notesOf.get(doc);
	if (notes?.size) {
		readWith.set(slides, { notes, seen: new Map(notes) });
	}
}

/** The live text of an element, if this page wrote any. */
export type LiveText = (slideId: string, elementId: string) => TextSegment[] | undefined;

/** Live text in `room`, or undefined when there is none. */
export function liveTextIn(room: readonly PptxSlide[]): LiveText | undefined {
	const seen = readWith.get(room)?.seen;
	if (!seen) {
		return undefined;
	}
	return (slideId, elementId) => {
		const delta = seen.get(keyOf(slideId, elementId)) ?? seen.get(keyOf(undefined, elementId));
		return delta && (decodeDelta([...delta]) as unknown as TextSegment[]);
	};
}

/** `room` is the baseline now, so the notes it was read with are spent. */
export function settleLiveText(room: readonly PptxSlide[]): void {
	const read = readWith.get(room);
	for (const [key, delta] of read?.seen ?? []) {
		if (read?.notes.get(key) === delta) {
			read.notes.delete(key);
		}
	}
	readWith.delete(room);
}
