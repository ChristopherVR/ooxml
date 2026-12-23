/**
 * A value read from the text being edited, kept until it changes, with word of its changes: what the
 * Home tab and the Format pane show follows the caret without redrawing at every move of it.
 *
 * @module render/live-reading
 */
import { HELD_PARAGRAPHS_EVENT } from './held-paragraphs';

export interface LiveReading<S, V> {
	/** The value for `subject` now: the same object until what it stands for changes. */
	read(subject: S | undefined): V;
	/**
	 * Calls `onChange` when the caret or the typing changes what {@link read} last returned. With a
	 * `host` it stops by itself once that node has left the page.
	 */
	subscribe(onChange: () => void, host?: Node): () => void;
}

function listen(check: () => void): () => void {
	document.addEventListener('selectionchange', check);
	document.addEventListener('input', check);
	document.addEventListener(HELD_PARAGRAPHS_EVENT, check);
	return () => {
		document.removeEventListener('selectionchange', check);
		document.removeEventListener('input', check);
		document.removeEventListener(HELD_PARAGRAPHS_EVENT, check);
	};
}

/** The checks of each host, which live as long as it does. */
const hostChecks = new WeakMap<Node, Set<() => void>>();

/**
 * {@link listen} until `host` has left the page. The document holds neither `host` nor `check`,
 * so a closed viewer can be freed before the next caret move.
 */
function listenWhileAlive(host: Node, check: () => void): () => void {
	const checks = hostChecks.get(host) ?? new Set();
	hostChecks.set(host, checks.add(check));
	const stop = listenWeakly(new WeakRef(host), new WeakRef(check));
	return () => {
		stop();
		checks.delete(check);
	};
}

/** Apart from {@link listenWhileAlive}, whose variables a listener made there would keep. */
function listenWeakly(host: WeakRef<Node>, check: WeakRef<() => void>): () => void {
	const stop = listen(() => {
		if (host.deref()?.isConnected) {
			check.deref()?.();
		} else {
			stop();
		}
	});
	return stop;
}

/** A {@link LiveReading} of `take`; two values are the same when `keyOf` says the same of them. */
export function createLiveReading<S, V>(
	take: (subject: S | undefined) => V,
	keyOf: (value: V, subject: S | undefined) => unknown,
): LiveReading<S, V> {
	let subject: S | undefined;
	let key: string | undefined;
	let value: V;
	const refresh = (): V => {
		const next = take(subject);
		const nextKey = JSON.stringify(keyOf(next, subject)) ?? '';
		if (nextKey !== key) {
			key = nextKey;
			value = next;
		}
		return value;
	};
	return {
		read: (shown) => {
			subject = shown;
			return refresh();
		},
		subscribe: (onChange, host) => {
			if (typeof document === 'undefined') {
				return () => {};
			}
			const check = () => {
				const before = value;
				if (refresh() !== before) {
					onChange();
				}
			};
			return host ? listenWhileAlive(host, check) : listen(check);
		},
	};
}
