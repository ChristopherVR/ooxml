/**
 * collaboration-layouts.ts: the layouts of a shared deck, where the room and the file of this page
 * call them by different names.
 *
 * A name in the room means one layout for as long as slides have it, and only who gives the first
 * slide that name says what it means. Whoever starts a room uses the paths of their file, which
 * everybody else with that file has too. A layout that anybody adds later gets a name nobody else
 * can have thought of.
 *
 * The editor, its history and a save see paths of this page's own file, or, for a layout that is not
 * here, a name that is no path (`collaboration-layout-names.ts`). Both lead back to the name in the
 * room, whichever slide has them. Which layout is which, and how one that is missing gets here, is
 * worked out in `collaboration-layouts-session.ts`.
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import type { LayoutIds } from '../../core/carried/layout-chain';
import { readRoomLayoutName, roomLayoutName } from './collaboration-layout-names';
import { newMediaId } from './collaboration-media-token';
import type { YMapLike } from './collaboration-sync';

/** Key of a description in the `pptx:parts` map. */
export const DESCRIBED = 'l:';

/** What the room says about one of its layouts. */
export interface LayoutEntry {
	/** As the room has it. */
	readonly text: string;
	/** Of the file it is from (`packageFingerprint`), for the paths of whoever started the room. */
	readonly file?: string | undefined;
	readonly name?: string | undefined;
	/**
	 * When that file was first made, as a digest, or empty when it does not tell: a file keeps it,
	 * whatever becomes of its layouts.
	 */
	readonly made?: string | undefined;
	/**
	 * What the layout is: first as it was described, then as people's own edits left it. One without a
	 * master cannot be sent to anybody, and only who has the same file knows it.
	 */
	readonly ids: readonly LayoutIds[];
}

export interface RoomLayouts {
	/** Names this record in the layout names of slides. */
	readonly tag: string;
	/** Whether a viewer shows the room. Whoever only reads it gets the paths as they are. */
	isShown: boolean;
	/** Whether this page gave the room its first slides. */
	hasStarted: boolean;
	/** The paths in the room this page has looked for in its file. */
	readonly looked: Set<string>;
	/** By path in the room, for the layouts it describes. */
	readonly described: Map<string, LayoutEntry>;
	/** Path in this page's file, by path in the room. */
	readonly local: Map<string, string>;
	/** What this page called a layout of its file, or one from another room, in this room. */
	readonly names: Map<string, string>;
	/** Paths in the room this page is yet to describe, with the text when it has that already. */
	readonly brought: Map<string, string | undefined>;
	/** Path in the room, by slide. */
	readonly used: Map<string, string>;
	/** The path slides were last given here, by path in the room. */
	readonly shown: Map<string, string>;
	/** When each path first came from the room. */
	readonly seen: Map<string, number>;
	/** What was said of names that people made up, in case the room forgets it. */
	readonly told: Map<string, string>;
	/** Paths in the room of which nobody sent the layout, with whether it is too large to be sent. */
	readonly missing: Map<string, boolean>;
}

export const noRoomLayouts = (): RoomLayouts => ({
	tag: newMediaId().slice(0, 8),
	isShown: false,
	hasStarted: false,
	looked: new Set(),
	described: new Map(),
	local: new Map(),
	names: new Map(),
	brought: new Map(),
	used: new Map(),
	shown: new Map(),
	seen: new Map(),
	told: new Map(),
	missing: new Map(),
});

export function forgetLayouts(layouts: RoomLayouts): void {
	layouts.hasStarted = false;
	for (const part of Object.values(layouts) as unknown[])
		if (part instanceof Map || part instanceof Set) part.clear();
}

/** What the room gets as the layout of a slide that is about to be written. */
const sent = new WeakMap<PptxSlide, string>();

export const sentLayoutPath = (slide: PptxSlide): string | undefined =>
	sent.get(slide) ?? readRoomLayoutName(slide.layoutPath)?.path ?? slide.layoutPath;

/** The room some slides are about to be written to. */
export interface LayoutsTarget {
	readonly layouts: RoomLayouts;
	/** Those of every room the deck was in, by their tag. */
	readonly known: ReadonlyMap<string, RoomLayouts>;
	/** The `pptx:parts` map. */
	readonly map: () => YMapLike;
	/** The slides the room has now. */
	readonly inRoom: ReadonlyMap<string, YMapLike>;
}

export const newLayoutName = (): string => `ppt/slideLayouts/shared-${newMediaId()}.xml`;
/** Whether somebody added the layout after the room was started. */
export const isNewLayoutName = (path: string): boolean => /\/shared-[\da-f]{32}\.xml$/u.test(path);

function roomPathOf(target: LayoutsTarget, taken: ReadonlySet<unknown>, own: string, now: unknown) {
	const { layouts, known, map } = target;
	const { local, names, brought, shown } = layouts;
	const name = readRoomLayoutName(own);
	if (name?.tag === layouts.tag) {
		// The layout came since: the slide gets its path when it is read again.
		if (local.has(name.path)) shown.set(name.path, own);
		return name.path;
	}
	const before = name && known.get(name.tag);
	const part = name ? before?.local.get(name.path) : own;
	if (part === undefined) {
		const text = before?.described.get(name!.path)?.text;
		// The same room, entered again.
		if (now === name!.path && map().get(DESCRIBED + now) === text) return name!.path;
		const given = names.get(own) ?? newLayoutName();
		if (!names.has(own)) {
			names.set(own, given);
			const nobody = JSON.stringify({ v: 1, ids: [[newMediaId(), '']] });
			brought.set(given, text ?? nobody);
		}
		return given;
	}
	if (typeof now === 'string') {
		if (local.get(now) === part) return now;
		// It was read before a viewer showed the room.
		if (now === part && !local.has(now) && (shown.get(now) ?? now) === now) return now;
	}
	const given = names.get(part);
	if (given !== undefined && local.get(given) === part) return given;
	for (const [room, here] of local) if (here === part) return room;
	// It had a name in this room before the page left it.
	for (const { local: earlier, described } of known.values())
		for (const [room, here] of earlier) {
			const [first] = described.get(room)?.ids ?? [];
			if (here !== part || !first || local.has(room)) continue;
			if (!String(map().get(DESCRIBED + room)).includes(first.layout)) continue;
			local.set(room, part);
			return room;
		}
	if (typeof now === 'string' && layouts.isShown && !layouts.looked.has(now)) {
		// An old step of Undo, before this page has looked what the layouts of the room are: the slide
		// keeps its own, and is read again then.
		shown.set(now, part);
		return now;
	}
	const isFree = !taken.has(part) && map().get(DESCRIBED + part) === undefined;
	const isFirst = layouts.hasStarted && isFree;
	// Nobody at this page could say what another name means.
	if (!isFirst && !layouts.isShown) return part;
	const room = isFirst ? part : newLayoutName();
	local.set(room, part);
	names.set(part, room);
	brought.set(room, undefined);
	return room;
}

/** `slides` are about to be written. */
export function noteSentLayouts(target: LayoutsTarget, slides: readonly PptxSlide[]): void {
	const { layouts, inRoom } = target;
	if (inRoom.size === 0) layouts.hasStarted = true;
	const taken = new Set([...inRoom.values()].map((slide) => slide.get('layoutPath')));
	for (const slide of slides) {
		sent.delete(slide);
		const { id, layoutPath: own } = slide;
		if (typeof own !== 'string' || typeof id !== 'string') continue;
		const room = roomPathOf(target, taken, own, inRoom.get(id)?.get('layoutPath'));
		if (room !== own) sent.set(slide, room);
		layouts.used.set(id, room);
	}
}

/** The path slides with the layout `path` of the room have here. */
export function pathHere({ tag, isShown, local, described }: RoomLayouts, path: string): string {
	const part = local.get(path);
	if (part !== undefined || !isShown) return part ?? path;
	return roomLayoutName({ tag, path, isUntold: !described.has(path) });
}

/** Give a slide that was read from the room the path its layout has here. */
export function showLayout(layouts: RoomLayouts, slide: PptxSlide): void {
	const { id, layoutPath: room } = slide;
	if (typeof room !== 'string' || typeof id !== 'string') return;
	if (!layouts.seen.has(room)) layouts.seen.set(room, Date.now());
	layouts.used.set(id, room);
	slide.layoutPath = pathHere(layouts, room);
	layouts.shown.set(room, slide.layoutPath);
}
