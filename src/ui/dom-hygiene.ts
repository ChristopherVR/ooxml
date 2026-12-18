// Runs per test file on a shared worker (`isolate: false`): the DOM is reused across files, so
// whatever one file leaves on `document` or `window` (listeners, mounted nodes) would be seen by
// the next. Track the listeners still registered by this file and remove them when it ends, and
// clear the body and the selection and drop focus (a focused element left in a detached tree breaks later
// `activeElement` reads in happy-dom), so a file starts from the DOM an isolated worker would
// have given it.
//
// One implementation: the pptx binding packages call it from their own setup file too
// (viewers/pptx/scripts). It is a function, not top-level code, because with shared workers an
// imported module is evaluated once per worker while a setup file runs once per test file (which
// Vitest does not always do by itself; see vitest.runner.ts).
//
// Only live registrations are kept (removal, `once` and an aborted `signal` drop the entry), so a
// test that mounts and destroys many viewers does not have its listeners, and everything they close
// over, retained.
import { afterAll } from 'vitest';

type Entry = {
	target: EventTarget;
	type: string;
	listener: EventListenerOrEventListenerObject;
	capture: boolean;
};

const captureOf = (options?: boolean | EventListenerOptions): boolean =>
	typeof options === 'boolean' ? options : Boolean(options?.capture);

const FRAME_SHIM = Symbol.for('ooxml.test.frame-shim');

/**
 * Replaces jsdom's `requestAnimationFrame` with one timer per callback. jsdom drives every frame
 * (and its focus fixup) from one shared `setInterval` handle it looks up on the global at call
 * time. When a real frame is pending as a test fakes the timers, the real tick clears the handle
 * through the fake `clearInterval` (a no-op) and forgets it; the next frame or focus fixup asked
 * for while time is fake stores a fake handle, and once the real timers are back that handle
 * never fires and is never cleared, so no frame callback runs again in any later file on the
 * worker. Per-callback timers keep no state across a fake-timer install, so a lost callback is
 * only one a test faked and never advanced. Fake timers still replace this shim while installed
 * (`window` is the global in Vitest's jsdom environment).
 */
function installFrameShim(): (() => void) | undefined {
	const win = window as Window & { [FRAME_SHIM]?: () => void };
	if (win[FRAME_SHIM]) {
		return win[FRAME_SHIM];
	}
	if (!navigator.userAgent.includes('jsdom')) {
		return undefined;
	}
	const timers = new Map<number, ReturnType<typeof setTimeout>>();
	let lastId = 0;
	win.requestAnimationFrame = (callback: FrameRequestCallback): number => {
		const id = ++lastId;
		timers.set(
			id,
			setTimeout(() => {
				timers.delete(id);
				callback(performance.now());
			}, 1000 / 60),
		);
		return id;
	};
	win.cancelAnimationFrame = (id: number): void => {
		clearTimeout(timers.get(id));
		timers.delete(id);
	};
	const clearPendingFrames = () => {
		for (const handle of timers.values()) {
			clearTimeout(handle);
		}
		timers.clear();
	};
	win[FRAME_SHIM] = clearPendingFrames;
	return clearPendingFrames;
}

const MEDIA_SHIM = Symbol.for('ooxml.test.media-shim');

/**
 * happy-dom's `MediaQueryList.addEventListener` ignores its options, so a listener registered with a
 * `signal` outlives the abort, on a `resize` listener of the window that keeps a closed viewer
 * alive. Browsers and jsdom honour the signal; this makes happy-dom do the same. Each registration
 * gets a listener of its own, because happy-dom also forgets the first of two queries that share one.
 */
function installMediaQueryShim(): void {
	if (!navigator.userAgent.includes('HappyDOM')) return;
	// happy-dom does not expose the class, so its prototype comes from a query.
	const prototype = Object.getPrototypeOf(window.matchMedia('all')) as MediaQueryList & {
		[MEDIA_SHIM]?: true;
	};
	if (prototype[MEDIA_SHIM]) return;
	prototype[MEDIA_SHIM] = true;
	const add = prototype.addEventListener;
	prototype.addEventListener = function (
		this: MediaQueryList,
		type: string,
		listener: EventListenerOrEventListenerObject,
		options?: boolean | AddEventListenerOptions,
	) {
		const signal = typeof options === 'object' ? options.signal : undefined;
		if (!signal) return add.call(this, type, listener, options);
		if (signal.aborted) return;
		const own = (event: Event) =>
			typeof listener === 'function' ? listener.call(this, event) : listener.handleEvent(event);
		add.call(this, type, own);
		signal.addEventListener('abort', () => this.removeEventListener(type, own), { once: true });
	} as MediaQueryList['addEventListener'];
}

/** Install the tracking for the current test file; call it from a setup file. */
export function installDomHygiene(): void {
	if (typeof document === 'undefined' || typeof window === 'undefined') {
		return;
	}
	const clearPendingFrames = installFrameShim();
	installMediaQueryShim();
	const stopTracking = trackPageListeners();
	afterAll(() => {
		clearPendingFrames?.();
		stopTracking();
		(document.activeElement as HTMLElement | null)?.blur?.();
		// A selection left anchored in a mounted editor is read by the next file's inline-edit code.
		window.getSelection?.()?.removeAllRanges();
		document.body?.replaceChildren();
	});
}

/**
 * Tracks the listeners added to `document` and `window` from now on. The returned function ends the
 * tracking and removes the ones still registered.
 *
 * A wrapper can outlive its tracking: Vitest calls `vi.restoreAllMocks()` after each file, which
 * also repeats the restore of a spy that was already restored. A spy taken on `addEventListener`
 * then puts the finished file's wrapper back, after the teardown. Such a wrapper must only pass the
 * call on: if it kept recording, nothing would ever drop its entries (removals go through the next
 * file's wrapper), and every later viewer in the worker would stay alive.
 */
export function trackPageListeners(): () => void {
	let tracking = true;
	// Keyed by listener so a lookup stays cheap however many listeners a file registers.
	const live = new Map<EventListenerOrEventListenerObject, Entry[]>();
	const matches = (entry: Entry, target: EventTarget, type: string, capture: boolean) =>
		entry.target === target && entry.type === type && entry.capture === capture;
	const drop = (
		listener: EventListenerOrEventListenerObject,
		target: EventTarget,
		type: string,
		capture: boolean,
	) => {
		const kept = live.get(listener)?.filter((entry) => !matches(entry, target, type, capture));
		if (kept?.length) {
			live.set(listener, kept);
		} else {
			live.delete(listener);
		}
	};
	const restore: (() => void)[] = [];
	for (const target of [document, window] as EventTarget[]) {
		const add = target.addEventListener;
		const remove = target.removeEventListener;
		target.addEventListener = function (
			this: EventTarget,
			type: string,
			listener: EventListenerOrEventListenerObject | null,
			options?: boolean | AddEventListenerOptions,
		) {
			const once = typeof options === 'object' && options !== null && options.once === true;
			const signal = typeof options === 'object' ? options?.signal : undefined;
			if (tracking && listener && !once && !signal?.aborted) {
				const capture = captureOf(options);
				const entries = live.get(listener) ?? [];
				if (!entries.some((entry) => matches(entry, target, type, capture))) {
					entries.push({ target, type, listener, capture });
					live.set(listener, entries);
					signal?.addEventListener('abort', () => drop(listener, target, type, capture), {
						once: true,
					});
				}
			}
			return add.call(this, type, listener, options);
		} as EventTarget['addEventListener'];
		target.removeEventListener = function (
			this: EventTarget,
			type: string,
			listener: EventListenerOrEventListenerObject | null,
			options?: boolean | EventListenerOptions,
		) {
			if (listener) {
				drop(listener, target, type, captureOf(options));
			}
			return remove.call(this, type, listener, options);
		} as EventTarget['removeEventListener'];
		restore.push(() => {
			target.addEventListener = add;
			target.removeEventListener = remove;
		});
	}
	return () => {
		tracking = false;
		for (const undo of restore) {
			undo();
		}
		for (const entries of live.values()) {
			for (const { target, type, listener, capture } of entries) {
				target.removeEventListener(type, listener, capture);
			}
		}
		live.clear();
	};
}
