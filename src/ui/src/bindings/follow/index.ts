// What a hook beside an editor follows: the element behind whatever a framework hands over (a
// component's handle, an Angular component instance, the element itself), through mount, unmount
// and remount. The collaboration and assistant controllers are built on it. No framework imports.
import { stateOf } from '../state';

/** `subscribe` / `getSnapshot` plus the target it follows: what every framework adapter drives. */
export interface FollowController<S> {
	subscribe(onChange: () => void): () => void;
	/** The same object until something changed. */
	getSnapshot(): S;
	/** Follows a handle, a component instance or an element; `null` follows nothing. */
	follow(target: unknown): void;
	/** Stops following. Safe to call twice, and `follow` may run again (React StrictMode). */
	release(): void;
}

const isElement = (value: object): boolean =>
	typeof (value as Partial<EventTarget>).addEventListener === 'function';

/** The object that carries the binding's state store: the handle, or an instance's `handle`. */
function handleOf(target: object): object {
	if (stateOf(target)) return target;
	const inner = (target as { handle?: unknown }).handle;
	return typeof inner === 'object' && inner !== null ? inner : target;
}

/** The element `target` shows now; `undefined` before mount and after unmount. */
export function elementOf<E>(target: unknown): E | undefined {
	if (typeof target !== 'object' || target === null) return undefined;
	if (isElement(target)) return target as E;
	try {
		return ((handleOf(target) as { element?: E | null }).element ?? undefined) as E | undefined;
	} catch {
		// A handle's `element` throws while nothing is mounted.
		return undefined;
	}
}

export interface ElementFollower<E> {
	readonly element: E | undefined;
	follow(target: unknown): void;
}

/** Calls `changed` whenever the element behind the followed target appears, goes or is replaced. */
export function createElementFollower<E>(
	changed: (element: E | undefined) => void,
): ElementFollower<E> {
	let target: unknown;
	let element: E | undefined;
	let stop: (() => void) | undefined;
	const sync = () => {
		const next = elementOf<E>(target);
		if (next === element) return;
		element = next;
		changed(next);
	};
	return {
		get element() {
			return element;
		},
		follow(next) {
			if (next !== target) {
				stop?.();
				target = next;
				// A binding's store notifies on mount and unmount, so one handle follows remounts.
				stop =
					typeof next === 'object' && next !== null
						? stateOf(handleOf(next))?.subscribe(sync)
						: undefined;
			}
			sync();
		},
	};
}
