/**
 * collaboration-media-host.ts: reading a room's media back from the host's own storage.
 *
 * Any peer can add references to the room, so only a few are read at once, and observers are
 * told of the files that arrived together: each notice makes a binding read the whole deck.
 */

/** Reads one stored file, or `undefined` (or a rejection) when it cannot be read. */
export type HostMediaLoader = (reference: string, type: string) => Promise<Uint8Array | undefined>;

/** How many stored files one document reads at the same time. */
export const MAX_CONCURRENT_MEDIA_LOADS = 6;

/** How long files that arrive while others are still being read wait to be reported together. */
const NOTICE_DELAY_MS = 250;

interface Request {
	readonly reference: string;
	readonly type: string;
	readonly entry: unknown;
	readonly revision: number;
}

export interface HostMediaReader {
	/** Read through `loader` from now on; files that could not be read are tried again. */
	setLoader: (loader: HostMediaLoader | undefined) => void;
	/** Ask for media `id`, and say whether it is on its way. */
	request: (
		id: string,
		reference: string,
		type: string,
		entry: unknown,
	) => 'pending' | 'unreadable';
	dispose: () => void;
}

/**
 * A reader that gives each file to `onLoaded` once, and calls `onChange` when files arrived,
 * could not be read, or may be asked for again.
 */
export function createHostMediaReader(
	onLoaded: (id: string, bytes: Uint8Array, request: Request) => void,
	onChange: () => void,
): HostMediaReader {
	const queue = new Map<string, Request>();
	const active = new Map<string, Request>();
	const unreadable = new Map<string, unknown>();
	let loader: HostMediaLoader | undefined;
	let revision = 0;
	let timer: ReturnType<typeof setTimeout> | undefined;
	let disposed = false;

	const flush = (): void => {
		clearTimeout(timer);
		timer = undefined;
		onChange();
	};

	const read = async (id: string, request: Request, from: HostMediaLoader): Promise<void> => {
		let bytes: Uint8Array | undefined;
		try {
			bytes = await from(request.reference, request.type);
		} catch {
			// Reported below like a file the host does not have.
		}
		active.delete(id);
		if (disposed) {
			return;
		}
		if (request.revision === revision) {
			if (bytes instanceof Uint8Array && bytes.length > 0) {
				onLoaded(id, bytes, request);
			} else {
				unreadable.set(id, request.entry);
			}
		}
		pump();
		if (active.size === 0) {
			flush();
		} else {
			timer ??= setTimeout(flush, NOTICE_DELAY_MS);
		}
	};

	const pump = (): void => {
		for (const [id, request] of queue) {
			if (!loader || active.size >= MAX_CONCURRENT_MEDIA_LOADS) {
				return;
			}
			if (active.has(id)) continue;
			queue.delete(id);
			active.set(id, request);
			void read(id, request, loader);
		}
	};

	return {
		setLoader(next) {
			if (disposed || next === loader) {
				return;
			}
			const retry = loader !== undefined || unreadable.size > 0;
			loader = next;
			revision++;
			// Queued requests belong to the old attachment. Observers can request current entries again.
			queue.clear();
			unreadable.clear();
			if (retry) timer ??= setTimeout(flush, 0);
		},
		request(id, reference, type, entry) {
			if (disposed) return 'unreadable';
			if (!loader || unreadable.get(id) === entry) {
				unreadable.set(id, entry);
				return 'unreadable';
			}
			const running = active.get(id);
			if (
				(running?.revision === revision && running.entry === entry) ||
				queue.get(id)?.entry === entry
			) {
				return 'pending';
			}
			queue.set(id, { reference, type, entry, revision });
			pump();
			return 'pending';
		},
		dispose() {
			disposed = true;
			clearTimeout(timer);
			queue.clear();
			unreadable.clear();
		},
	};
}
