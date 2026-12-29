/**
 * shared-slide-rooms.ts: the collaboration rooms this page is in, for what marks the slides that
 * others changed (`controller/slide-changes-controller.ts`). Small and free of Yjs, so it can stay
 * in every viewer's first download.
 *
 * @module render/shared-slide-rooms
 */
export interface SharedSlideRoom {
	/** The session's Y.Doc. */
	readonly doc: object;
	/** Tells this room from others: the server and the room's name. */
	readonly roomKey: string;
	/** The name others see; written beside a slide this person changes. */
	readonly userName: string;
	/** False for a viewer of the session, which writes nothing into the room. */
	readonly canWrite: boolean;
}

const rooms = new Set<SharedSlideRoom>();
const listeners = new Set<() => void>();
const changed = (): void => {
	for (const listener of [...listeners]) listener();
};

export const sharedSlideRooms = (): readonly SharedSlideRoom[] => [...rooms];

/** Notes a session that is open. Returns what ends it. */
export function registerSharedSlideRoom(
	doc: unknown,
	config: { roomId: string; serverUrl?: string; userName?: string; role?: string },
): () => void {
	const room: SharedSlideRoom = {
		doc: doc as object,
		roomKey: `${config.serverUrl ?? ''}\0${config.roomId}`,
		userName: config.userName ?? '',
		canWrite: config.role !== 'viewer',
	};
	rooms.add(room);
	changed();
	return () => {
		if (rooms.delete(room)) changed();
	};
}

export function onSharedSlideRoomsChange(listener: () => void): () => void {
	listeners.add(listener);
	return () => listeners.delete(listener);
}
