import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
	type MemoryHub,
} from 'ooxml-core/collab';

const sessions: CollabSession[] = [];

/** A session of `name` in the room of `hub`, until {@link closeRooms}. */
export function sessionIn(hub: MemoryHub, name: string): CollabSession {
	const session = createCollabSession({
		roomId: 'word',
		provider: transportProvider({ transport: hub.createTransport('word') }),
		user: { name },
		heartbeatMs: 0,
		syncGraceMs: 0,
		teardown: false,
	});
	sessions.push(session);
	return session;
}

/**
 * A hub with somebody in it who only listens, as a server does. Who is alone on a hub is never
 * synchronized: that takes an answer. What is sent while `reaches` says no is lost.
 */
export function roomHub(reaches: () => boolean = () => true): MemoryHub {
	const hub = createMemoryHub({ filter: reaches });
	sessionIn(hub, 'Server');
	return hub;
}

/** Ends the sessions of a test. */
export function closeRooms(): void {
	for (const session of sessions.splice(0)) session.destroy();
}
