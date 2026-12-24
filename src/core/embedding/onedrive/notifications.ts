import type { OneDriveSocket } from './types';

/**
 * Change notifications of a drive, from the socket.io address Microsoft Graph returns
 * (`/drives/{id}/root/subscriptions/socketIo`). Written from the public protocol descriptions,
 * Engine.IO 4 and Socket.IO 5, for the one thing needed: to hear that something in the drive
 * changed. What a notification holds is not documented and never used; the caller asks Graph.
 */
export interface DriveNotifications {
	url: string;
	WebSocket: new (url: string) => OneDriveSocket;
	/** The service accepted the connection. */
	connected(): void;
	notified(): void;
	/** Called once, for any reason but {@link connectNotifications}' own stop. */
	closed(): void;
}

/** How long the service may take to accept a connection. */
const CONNECT_MS = 20_000;
/** An opening packet is a few numbers; anything longer is not one. */
const MAX_OPEN_LENGTH = 4096;

const seconds = (value: unknown, fallback: number) =>
	typeof value === 'number' && value > 0 && value <= 600_000 ? value : fallback;

export function connectNotifications(options: DriveNotifications): () => void {
	const source = new URL(options.url);
	// As every socket.io client does: the path is the namespace, the query goes with the handshake.
	const namespace = source.pathname === '/' ? '' : `${source.pathname},`;
	const target = new URL('/socket.io/', source);
	target.protocol = 'wss:';
	target.search = source.search;
	target.searchParams.set('EIO', '4');
	target.searchParams.set('transport', 'websocket');

	let isDone = false;
	let alive = CONNECT_MS;
	let timer: ReturnType<typeof setTimeout> | undefined;
	const socket = new options.WebSocket(target.href);
	const finish = () => {
		if (isDone) return false;
		isDone = true;
		clearTimeout(timer);
		socket.onmessage = socket.onclose = socket.onerror = null;
		socket.close();
		return true;
	};
	const lost = () => {
		if (finish()) options.closed();
	};
	const expect = () => {
		clearTimeout(timer);
		timer = setTimeout(lost, alive);
	};
	socket.onclose = lost;
	socket.onerror = lost;
	socket.onmessage = ({ data }) => {
		if (typeof data !== 'string') return;
		if (data.startsWith('0')) {
			let open: { pingInterval?: unknown; pingTimeout?: unknown } | null = null;
			try {
				if (data.length <= MAX_OPEN_LENGTH) open = JSON.parse(data.slice(1));
			} catch {
				// Not the protocol this speaks.
			}
			if (!open || typeof open !== 'object') return lost();
			socket.send(`40${namespace}`);
			// The service must accept the namespace in time; pings alone do not mean that it did.
			alive = Math.max(
				CONNECT_MS,
				seconds(open.pingInterval, 25_000) + seconds(open.pingTimeout, 20_000),
			);
		} else if (data === '2') {
			socket.send('3');
			expect();
		} else if (data.startsWith(`40${namespace}`)) {
			expect();
			options.connected();
		} else if (data.startsWith(`42${namespace}`)) {
			expect();
			if (/^\d*\["notification"/u.test(data.slice(2 + namespace.length, 64 + namespace.length)))
				options.notified();
		} else if (data === '1' || data.startsWith(`41${namespace}`) || data.startsWith('44')) lost();
	};
	expect();
	return () => void finish();
}
