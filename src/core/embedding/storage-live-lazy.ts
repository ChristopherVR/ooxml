import type { DocumentLiveSource } from './storage';
import type { LiveSession } from './storage-live';
import type { VersionedFile } from './versioned-storage';

/** Until live changes are asked for again when their code could not be loaded. */
const RETRY_MS = 30_000;

export const loadLiveRuntime = () => import('#live-runtime');

/** Live changes are off for most hosts, so their code loads when they are first used. */
export function lazyLiveSource<F extends VersionedFile>(
	session: LiveSession<F>,
): DocumentLiveSource {
	let loading: Promise<DocumentLiveSource> | undefined;
	const load = () =>
		(loading ??= loadLiveRuntime().then(
			({ createLiveSource }) => createLiveSource(session),
			(error: unknown) => {
				loading = undefined;
				throw error;
			},
		));
	return {
		watch(listener) {
			let isStopped = false;
			let stop: (() => void) | undefined;
			let timer: ReturnType<typeof setTimeout> | undefined;
			const start = () =>
				load().then(
					(source) => {
						if (!isStopped) stop = source.watch(listener);
					},
					() => {
						if (isStopped) return;
						listener({ type: 'connection', connection: 'offline' });
						timer = setTimeout(start, RETRY_MS);
					},
				);
			void start();
			return () => {
				isStopped = true;
				clearTimeout(timer);
				stop?.();
			};
		},
		pull: (bytes, options) => {
			const snapshot = bytes?.slice();
			// In turn from now on, not from when the code is here: a save asked for meanwhile would make
			// these bytes look like edits that take it back.
			return session.enqueue(async () => (await load()).pull(snapshot, options));
		},
	};
}
