/**
 * collaboration-layouts.ts: the layouts of a shared deck, where the room and the file of this page
 * call them by different names.
 *
 * A slide in the room has the path its layout has in the file of whoever gave it. In another file
 * that path can be of another layout, or of none. The editor, its history and a save only ever see
 * paths of this page's own file: a slide gets that path as it is read from the room, and the room
 * keeps its own as the slide is written. Which is which, and how a layout that is missing gets
 * here, is worked out in `collaboration-layouts-session.ts`; until then a path stays as it is.
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import type { LayoutIds } from '../../core/carried/layout-chain';

/** What the room says about one of its layouts. */
export interface LayoutEntry {
	/** Of the file it is from (`packageFingerprint`). */
	readonly file?: string | undefined;
	readonly name?: string | undefined;
	/** The same layout before and after edits somebody made to it, the last one at the end. */
	readonly ids: readonly LayoutIds[];
}

interface Shown {
	/** The path the room has, and the one the slide has here. */
	readonly room: string;
	readonly local: string;
	/** The one it had here before the layout was known. */
	readonly before?: string | undefined;
}

export interface RoomLayouts {
	/** By path in the room, for the layouts it describes. */
	readonly described: Map<string, LayoutEntry>;
	/** Path in this page's file, by path in the room. */
	readonly local: Map<string, string>;
	/** What the room calls a layout of this file whose path has another one there. */
	readonly renamed: Map<string, string>;
	/** Paths in the room this page gave slides, until it has described them. */
	readonly brought: Set<string>;
	/** By slide. */
	readonly shown: Map<string, Shown>;
	/** When each path first came from the room. */
	readonly seen: Map<string, number>;
	/** Paths in the room of which nobody sent the layout, with whether it is too large to be sent. */
	readonly missing: Map<string, boolean>;
}

export const noRoomLayouts = (): RoomLayouts => ({
	described: new Map(),
	local: new Map(),
	renamed: new Map(),
	brought: new Set(),
	shown: new Map(),
	seen: new Map(),
	missing: new Map(),
});

export function forgetLayouts(layouts: RoomLayouts): void {
	for (const part of Object.values(layouts) as { clear: () => void }[]) part.clear();
}

/** What the room gets as the layout of a slide that is about to be written. */
const sent = new WeakMap<PptxSlide, string>();

export const sentLayoutPath = (slide: PptxSlide): string | undefined =>
	sent.get(slide) ?? slide.layoutPath;

function roomPathOf({ local, renamed }: RoomLayouts, path: string): string {
	if (local.get(path) === path) return path;
	for (const [room, here] of local) if (here === path) return room;
	const name = renamed.get(path);
	if (name === undefined) return path;
	local.set(name, path);
	return name;
}

/** `slides` are about to be written; `inRoom` gives the path the room has for a slide now. */
export function noteSentLayouts(
	layouts: RoomLayouts,
	slides: readonly PptxSlide[],
	inRoom: (id: string) => unknown,
): void {
	for (const slide of slides) {
		sent.delete(slide);
		const { id, layoutPath: own } = slide;
		if (typeof own !== 'string' || typeof id !== 'string') continue;
		const now = inRoom(id);
		const shown = layouts.shown.get(id);
		// Nobody chose a layout here: the slide can also have the path from before it was known.
		const isKept = shown?.room === now && (own === shown?.local || own === shown?.before);
		const room = isKept ? shown!.room : roomPathOf(layouts, own);
		if (room !== now) layouts.brought.add(room);
		if (room !== own) sent.set(slide, room);
		if (!isKept || own === shown!.local) layouts.shown.set(id, { room, local: own });
	}
}

/** Give a slide that was read from the room the path its layout has here. */
export function showLayout(layouts: RoomLayouts, slide: PptxSlide): void {
	const { id, layoutPath: room } = slide;
	if (typeof room !== 'string' || typeof id !== 'string') return;
	if (!layouts.seen.has(room)) layouts.seen.set(room, Date.now());
	const local = layouts.local.get(room) ?? room;
	const shown = layouts.shown.get(id);
	const known = shown?.room === room ? shown : undefined;
	const before = known && known.local !== local ? known.local : known?.before;
	layouts.shown.set(id, { room, local, before });
	if (local !== room) slide.layoutPath = local;
}
