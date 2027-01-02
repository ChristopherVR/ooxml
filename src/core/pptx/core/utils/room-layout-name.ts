/**
 * The layout path of a slide from a room, while this page has no
 * layout for it.
 *
 * Such a path says nothing about this person's own file, which can have another layout under it. So
 * the slide gets a name that is no path, from which the path in the room can be told again wherever
 * the slide goes: a copy of it, a deleted slide that comes back, an old step of Undo. A path without
 * that name is always one of this person's own file.
 *
 * @module core/utils/room-layout-name
 */
const NAME = /^room-layout:(\w+)(~?):([^]*)$/u;

export interface RoomLayoutName {
	/** The session at this page it came from (`RoomLayouts.tag`). */
	readonly tag: string;
	/** The path in the room. */
	readonly path: string;
	/** Nobody said what the layout is. The one with the same path in this file is shown, if any. */
	readonly isUntold: boolean;
}

export const roomLayoutName = ({ tag, path, isUntold }: RoomLayoutName): string =>
	`room-layout:${tag}${isUntold ? '~' : ''}:${path}`;

export function readRoomLayoutName(path: string | undefined): RoomLayoutName | undefined {
	const [, tag, mark, room] = (path && NAME.exec(path)) || [];
	return tag === undefined ? undefined : { tag, path: room!, isUntold: mark === '~' };
}

/**
 * The layout of this person's file that `layoutPath`, of a slide, is shown with; `undefined` when
 * the slide has one in the room that is not here.
 */
export function shownLayoutPath(layoutPath: string | undefined): string | undefined {
	const name = readRoomLayoutName(layoutPath);
	if (!name) return layoutPath;
	return name.isUntold ? name.path : undefined;
}
