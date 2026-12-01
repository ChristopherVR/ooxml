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
// Only live registrations are kept (removal and `once` drop the entry), so a test that mounts and
// destroys many viewers does not have its listeners, and everything they close over, retained.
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

/** Install the tracking for the current test file; call it from a setup file. */
export function installDomHygiene(): void {
	if (typeof document === 'undefined' || typeof window === 'undefined') {
		return;
	}
	const clearPendingFrames = installFrameShim();
	// Keyed by listener so a lookup stays cheap however many listeners a file registers.
	const live = new Map<EventListenerOrEventListenerObject, Entry[]>();
	const matches = (entry: Entry, target: EventTarget, type: string, capture: boolean) =>
		entry.target === target && entry.type === type && entry.capture === capture;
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
			if (listener && !once) {
				const capture = captureOf(options);
				const entries = live.get(listener) ?? [];
				if (!entries.some((entry) => matches(entry, target, type, capture))) {
					entries.push({ target, type, listener, capture });
					live.set(listener, entries);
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
			const capture = captureOf(options);
			const entries = listener ? live.get(listener) : undefined;
			if (entries) {
				const kept = entries.filter((entry) => !matches(entry, target, type, capture));
				if (kept.length > 0) {
					live.set(listener!, kept);
				} else {
					live.delete(listener!);
				}
			}
			return remove.call(this, type, listener, options);
		} as EventTarget['removeEventListener'];
		restore.push(() => {
			target.addEventListener = add;
			target.removeEventListener = remove;
		});
	}
	afterAll(() => {
		clearPendingFrames?.();
		for (const undo of restore) {
			undo();
		}
		for (const entries of live.values()) {
			for (const { target, type, listener, capture } of entries) {
				target.removeEventListener(type, listener, capture);
			}
		}
		live.clear();
		(document.activeElement as HTMLElement | null)?.blur?.();
		// A selection left anchored in a mounted editor is read by the next file's inline-edit code.
		window.getSelection?.()?.removeAllRanges();
		document.body?.replaceChildren();
	});
}
