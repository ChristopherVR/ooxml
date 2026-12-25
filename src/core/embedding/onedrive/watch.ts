import type { StorageWatcher } from '../versioned-storage';
import { connectNotifications } from './notifications';
import type { OneDriveError, OneDriveLiveOptions } from './types';

export interface DriveWatch extends OneDriveLiveOptions, StorageWatcher {
	/** Asks Graph for a fresh notification address of the drive. */
	subscribe(): Promise<string>;
}

const POLL_MS = 15_000;
const MIN_POLL_MS = 5_000;
/** With notifications a question is only a safeguard against a lost one. */
const SAFEGUARD_MS = 120_000;
/** In a tab nobody looks at. */
const HIDDEN_MS = 120_000;
const MAX_WAIT_MS = 300_000;
/** Several notifications come for one save. */
const SETTLE_MS = 400;
/** The least time between two checks, however often a busy drive tells of changes. */
const MIN_GAP_MS = 2_000;
/** After this many connections that never worked, the drive is only asked. */
const MAX_REFUSALS = 4;

const isHidden = () =>
	(globalThis as { document?: { visibilityState?: string } }).document?.visibilityState ===
	'hidden';

/** Calls `check` when something in the drive changed, and now and then anyway. */
export function watchDrive(watch: DriveWatch): () => void {
	const interval = Math.max(MIN_POLL_MS, watch.pollMs || POLL_MS);
	const Socket =
		watch.WebSocket ??
		(globalThis as { WebSocket?: NonNullable<OneDriveLiveOptions['WebSocket']> }).WebSocket;
	let isStopped = false;
	let isPushed = false;
	let isChecking = false;
	let isDue = false;
	/** A check that something asked for is waiting; more reasons must not put it off. */
	let isSoon = false;
	/** Notifications worked on this connection before. */
	let hasWorked = false;
	let failures = 0;
	let refusals = 0;
	/** Graph asked to be left alone until then. */
	let quietUntil = 0;
	let lastCheck = 0;
	let timer: ReturnType<typeof setTimeout> | undefined;
	let subscribeTimer: ReturnType<typeof setTimeout> | undefined;
	let disconnect: (() => void) | undefined;

	const report = () => watch.connection(failures ? 'offline' : isPushed ? 'push' : 'poll');
	const backOff = (count: number) => Math.min(MAX_WAIT_MS, interval * 2 ** Math.min(count, 10));

	function next(delay?: number): void {
		if (isStopped) return;
		clearTimeout(timer);
		isSoon = false;
		const usual = isPushed ? SAFEGUARD_MS : isHidden() ? HIDDEN_MS : interval;
		const wait = delay ?? (failures ? backOff(failures) : usual * (0.9 + Math.random() * 0.2));
		timer = setTimeout(
			() => void check(),
			Math.max(wait, Math.max(quietUntil, lastCheck + MIN_GAP_MS) - Date.now()),
		);
	}
	function again(): void {
		next(SETTLE_MS);
		isSoon = true;
	}
	function soon(): void {
		if (!isSoon) again();
	}
	async function check(): Promise<void> {
		isSoon = false;
		if (isChecking) {
			isDue = true;
			return;
		}
		isChecking = true;
		isDue = false;
		lastCheck = Date.now();
		const before = failures;
		try {
			await watch.check();
			failures = 0;
		} catch (error) {
			failures += 1;
			rest(error);
		} finally {
			isChecking = false;
		}
		if (isStopped) return;
		if (!before !== !failures) report();
		// Something changed meanwhile, which this check may not have seen.
		if ((isDue || isSoon) && !failures) again();
		else next();
	}
	function rest(error: unknown): void {
		const wait = (error as OneDriveError | undefined)?.retryAfterMs;
		if (wait) quietUntil = Math.max(quietUntil, Date.now() + wait);
	}

	async function subscribe(): Promise<void> {
		let url: string;
		try {
			url = await watch.subscribe();
		} catch (error) {
			rest(error);
			return resubscribe();
		}
		if (isStopped) return;
		try {
			disconnect = connectNotifications({
				url,
				WebSocket: Socket!,
				connected() {
					refusals = 0;
					isPushed = hasWorked = true;
					report();
					// Something may have changed while nobody told.
					soon();
				},
				notified: soon,
				closed() {
					const wasPushed = isPushed;
					isPushed = false;
					if (wasPushed) {
						report();
						next();
					}
					resubscribe();
				},
			});
		} catch {
			resubscribe();
		}
	}
	function resubscribe(): void {
		disconnect = undefined;
		refusals += 1;
		if (isStopped || refusals >= MAX_REFUSALS) return;
		subscribeTimer = setTimeout(
			() => void subscribe(),
			Math.max(backOff(refusals - 1), quietUntil - Date.now()),
		);
	}

	const shown = () => {
		if (isHidden()) return;
		soon();
		// A long time offline used up the attempts.
		if (!hasWorked || refusals < MAX_REFUSALS) return;
		refusals = 0;
		void subscribe();
	};
	const page = (globalThis as { document?: EventTarget }).document;
	page?.addEventListener?.('visibilitychange', shown);
	globalThis.addEventListener?.('online', shown);
	report();
	next();
	if (Socket && watch.notifications !== false) void subscribe();
	return () => {
		isStopped = true;
		clearTimeout(timer);
		clearTimeout(subscribeTimer);
		disconnect?.();
		page?.removeEventListener?.('visibilitychange', shown);
		globalThis.removeEventListener?.('online', shown);
	};
}
