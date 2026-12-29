/**
 * collaboration-slide-changes.ts: what each slide of a room holds, as short fingerprints, so a
 * viewer can tell which slides were changed since its user saw them.
 *
 * The fingerprints are made from the room itself, not from the parsed deck, so every participant
 * gets the same ones for the same state. Nothing here is kept in the deck or written into a file.
 * The optional top-level map `pptx:changes` says who last changed a slide; a client that does not
 * know it ignores it, and a note that no longer matches its slide is not believed.
 */
import { sanitizeUserName } from 'ooxml-core/collab/light';
import { sha256 } from 'ooxml-core/digest';

import { isEditNoteKey } from './collaboration-edits';
import { valuesOfDeck } from './collaboration-room-values';
import type { YArrayLike, YDocLike, YMapLike } from './collaboration-sync';
import { YDOC_SLIDES_KEY } from './collaboration-sync';
import type { PptxSlide } from 'ooxml-core/pptx';

export const YDOC_CHANGES_KEY = 'pptx:changes';

/** The kinds of change that are told apart. Comments have their own unread marks. */
export type SlideChangePart = 'objects' | 'notes' | 'settings';
export const SLIDE_CHANGE_PARTS: readonly SlideChangePart[] = ['objects', 'notes', 'settings'];

export interface RoomSlideFingerprint {
	readonly id: string;
	readonly parts: Readonly<Record<SlideChangePart, string>>;
}

/** Fields that say where a slide is or how it was read, not what is on it. */
const IGNORED_SLIDE_FIELDS = new Set([
	'id',
	'rId',
	'slideId',
	'sourceSlideId',
	'slideNumber',
	'sectionName',
	'sectionId',
	'isDirty',
	'packageFingerprint',
	// Comments, comment parts and load warnings.
	'_cm',
	'_mc',
	'_wa',
	'_rx',
]);
const IGNORED_ELEMENT_FIELDS = new Set(['packageFingerprint', 'relationshipSourcePath', '_rx']);
const NOTES_FIELDS = new Set([
	'notes',
	'_ns',
	'_nsh',
	'_ncm',
	'notesCSldName',
	'notesShowMasterShapes',
	'notesShapes',
]);
const MEDIA_TOKEN = /ooxml-media:([0-9a-z]+)/giu;

interface MediaEntry {
	t?: unknown;
	b?: { length?: number };
}

const isMap = (value: unknown): value is YMapLike =>
	typeof (value as YMapLike | undefined)?.forEach === 'function' &&
	typeof (value as YMapLike).get === 'function';
const isList = (value: unknown): value is YArrayLike =>
	typeof (value as YArrayLike | undefined)?.toArray === 'function';
const isText = (value: unknown): value is { toDelta(): unknown } =>
	typeof (value as { toDelta?: unknown } | undefined)?.toDelta === 'function';

/**
 * A value of the room as one stable string. A media token is random for each room that is filled, so
 * it is replaced by the type and size of the file behind it.
 */
function stable(value: unknown, media: YMapLike, depth = 0): string {
	if (depth > 64) return '';
	if (typeof value === 'string') {
		return JSON.stringify(
			value.replace(MEDIA_TOKEN, (token, id: string) => {
				const entry = media.get(id) as MediaEntry | undefined;
				return entry ? `media:${String(entry.t)}:${entry.b?.length ?? 0}` : token;
			}),
		);
	}
	if (value === null || typeof value !== 'object') return JSON.stringify(value) ?? '';
	const next = (child: unknown) => stable(child, media, depth + 1);
	if (isText(value)) return next(value.toDelta());
	if (isList(value)) return `[${value.toArray().map(next).join()}]`;
	if (Array.isArray(value)) return `[${value.map(next).join()}]`;
	const entries: [string, unknown][] = [];
	if (isMap(value)) value.forEach((child, key) => entries.push([key, child]));
	else entries.push(...Object.entries(value));
	return `{${entries
		.filter(([key]) => !IGNORED_ELEMENT_FIELDS.has(key) && !isEditNoteKey(key))
		.sort(([a], [b]) => (a < b ? -1 : 1))
		.map(([key, child]) => `${key}:${next(child)}`)
		.join()}}`;
}

const digest = (text: string): string =>
	Array.from(sha256(new TextEncoder().encode(text)).subarray(0, 12), (byte) =>
		byte.toString(16).padStart(2, '0'),
	).join('');

function fingerprint(slide: YMapLike, id: string, media: YMapLike): RoomSlideFingerprint {
	const fields: Record<SlideChangePart, [string, unknown][]> = {
		objects: [],
		notes: [],
		settings: [],
	};
	slide.forEach((value, key) => {
		if (IGNORED_SLIDE_FIELDS.has(key) || isEditNoteKey(key)) return;
		const part = key === 'elements' ? 'objects' : NOTES_FIELDS.has(key) ? 'notes' : 'settings';
		fields[part].push([key, value]);
	});
	const of = (part: SlideChangePart) =>
		digest(
			fields[part]
				.sort(([a], [b]) => (a < b ? -1 : 1))
				.map(([key, value]) => `${key}:${stable(value, media)}`)
				.join('\n'),
		);
	return { id, parts: { objects: of('objects'), notes: of('notes'), settings: of('settings') } };
}

const slideIdOf = (value: unknown): string | undefined => {
	const id = isMap(value) ? value.get('id') : undefined;
	return typeof id === 'string' ? id : undefined;
};

/**
 * The fingerprint of each slide of the room (or of those in `only`), in its order; the first copy
 * of an id counts.
 */
export function fingerprintRoomSlides(
	doc: YDocLike,
	only?: ReadonlySet<string>,
): RoomSlideFingerprint[] {
	const media = doc.getMap('pptx:media');
	const seen = new Set<string>();
	return doc
		.getArray(YDOC_SLIDES_KEY)
		.toArray()
		.flatMap((slide) => {
			const id = slideIdOf(slide);
			if (id === undefined || seen.has(id) || only?.has(id) === false) return [];
			seen.add(id);
			return [fingerprint(slide as YMapLike, id, media)];
		});
}

interface SlideEvent {
	path?: readonly (string | number)[];
	changes?: { added?: Iterable<{ content?: { getContent?(): unknown[] } }> };
}

/** The ids of the slides that the events of a deep observer of the slides touched. */
export function slideIdsOfEvents(doc: YDocLike, events: unknown): string[] {
	const slides = doc.getArray(YDOC_SLIDES_KEY);
	const ids: (string | undefined)[] = [];
	for (const event of (Array.isArray(events) ? events : []) as SlideEvent[]) {
		const index = event.path?.[0];
		if (typeof index === 'number') ids.push(slideIdOf(slides.get(index)));
		else {
			for (const item of event.changes?.added ?? []) {
				ids.push(...(item.content?.getContent?.() ?? []).map(slideIdOf));
			}
		}
	}
	return ids.filter((id): id is string => id !== undefined);
}

const combined = ({ parts }: RoomSlideFingerprint): string =>
	SLIDE_CHANGE_PARTS.map((part) => parts[part]).join('.');

/** Note that `name` made the slide what it is now. Written beside the deck, not into it. */
export function noteSlideAuthor(
	doc: YDocLike,
	slides: readonly RoomSlideFingerprint[],
	name: string,
	origin: unknown,
): void {
	const author = sanitizeUserName(name, '');
	if (!author || slides.length === 0) return;
	const map = doc.getMap(YDOC_CHANGES_KEY);
	doc.transact(() => {
		for (const slide of slides) map.set(slide.id, { n: author, h: combined(slide) });
	}, origin);
}

/** Who made a slide what it is now, when a client that says so did. A peer's data. */
export function slideAuthor(doc: YDocLike, slide: RoomSlideFingerprint): string | undefined {
	const note = doc.getMap(YDOC_CHANGES_KEY).get(slide.id) as
		| { n?: unknown; h?: unknown }
		| undefined;
	if (note?.h !== combined(slide) || typeof note.n !== 'string') return undefined;
	return sanitizeUserName(note.n, '') || undefined;
}

/** The rooms `slides` are, or were, shared in while their deck is open on this page. */
export const roomsOfDeck = (slides: readonly PptxSlide[]): object[] =>
	valuesOfDeck(slides)?.rooms() ?? [];
