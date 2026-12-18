// Collaboration for a host's own UI: one controller reports who is in the room of the editor it
// follows and joins or leaves on request. The element does the sharing (the embedding contract of
// `ooxml-core/collab`); this only decides who owns the room. The declarative `collaboration` prop
// always wins: `join` is refused while it is set, and a prop set later takes the room over.
import {
	COLLABORATION_CHANGE_EVENT,
	COLLABORATION_OFF_STATE,
	isUpdateRefusal,
	type CollaborationOptions,
	type CollaborationState,
	type CollaborativeEditor,
	type Collaborator,
} from 'ooxml-core/collab/light';
import { createElementFollower, type FollowController } from '../follow/index';
import { JOINED, SHARED, type CollaborationMarks } from './marks';

/**
 * Who asked for the room: the host's `collaboration` prop, `join` (of any controller), the editor's
 * own Share dialog (or its `startCollaboration`), or nobody.
 */
export type CollaborationOwner = 'none' | 'prop' | 'join' | 'editor';

export interface EditorCollaborationState extends CollaborationState {
	/** The editor is on the page. */
	mounted: boolean;
	/** `join` was called and the room is not open yet (no editor, no document, or connecting). */
	joining: boolean;
	owner: CollaborationOwner;
	/** Everybody in the room but this window. `people` lists this window first. */
	peers: readonly Collaborator[];
	/** Why the last join failed, or why sharing stopped. Cleared by `join` and `leave`. */
	error: Error | undefined;
}

export interface EditorCollaboration<
	O extends object = CollaborationOptions,
> extends FollowController<EditorCollaborationState> {
	/**
	 * Shares the document in a room. Before the editor is mounted it waits for it, and a remounted
	 * editor joins again. Resolves once the room is open (`synced` follows in the state); rejects
	 * when the `collaboration` prop or the Share dialog holds a room, when the room cannot be opened,
	 * or when `leave` or the prop replaces it. Failures are in `error` too, so the promise may be
	 * ignored. Joining another room from a joined one moves there.
	 */
	join(options: O): Promise<EditorCollaborationState>;
	/**
	 * Leaves the room `join` or the Share dialog opened and forgets it. Returns false, and changes
	 * nothing, when there is none or when the `collaboration` prop holds it: clear the prop instead.
	 */
	leave(): boolean;
	/** Restarts the connection, keeping the document and queued changes. False when not shared. */
	reconnect(): boolean;
}

export const COLLABORATION_PROP_MESSAGE =
	'The collaboration prop holds the room. Clear it before joining another.';
const BUSY_MESSAGE = 'Leave the current collaboration session first.';

const OFF: EditorCollaborationState = Object.freeze({
	...COLLABORATION_OFF_STATE,
	mounted: false,
	joining: false,
	owner: 'none',
	peers: [],
	error: undefined,
});

/** How each editor element reports a failure: the detail is the error, or holds it. */
const ERROR_EVENTS = ['document-error', 'workbook-error'] as const;

type SharedElement<O> = EventTarget &
	Omit<CollaborativeEditor, 'collaboration'> & {
		collaboration: O | null;
		readonly isConnected?: boolean;
	} & CollaborationMarks;

interface Join<O> {
	readonly options: O;
	readonly promise: Promise<EditorCollaborationState>;
	resolve(state: EditorCollaborationState): void;
	reject(error: Error): void;
	/** The room opened, or the join failed. */
	settled: boolean;
}

function startJoin<O>(options: O): Join<O> {
	let resolve!: Join<O>['resolve'];
	let reject!: Join<O>['reject'];
	const promise = new Promise<EditorCollaborationState>((yes, no) => {
		resolve = yes;
		reject = no;
	});
	// The state carries the failure too, so a host that ignores the promise sees no warning.
	promise.catch(() => undefined);
	return { options, promise, resolve, reject, settled: false };
}

const left = () => Object.assign(new Error('The room was left.'), { name: 'AbortError' });

function errorOf(event: Event): Error {
	const detail = (event as CustomEvent<unknown>).detail;
	const cause = detail instanceof Error ? detail : (detail as { error?: unknown } | null)?.error;
	return cause instanceof Error ? cause : new Error(String(cause ?? 'Sharing failed.'));
}

/** Creates a controller; point it at an editor with `follow` (a handle, an instance, an element). */
export function createEditorCollaboration<
	O extends object = CollaborationOptions,
>(): EditorCollaboration<O> {
	const listeners = new Set<() => void>();
	let wanted: Join<O> | undefined;
	let error: Error | undefined;
	let snapshot = OFF;
	let detach: (() => void) | undefined;
	/** The editor that gave up the joined room by itself: the user stopped sharing, or it is going. */
	let stopped: SharedElement<O> | undefined;

	const follower = createElementFollower<SharedElement<O>>((element) => {
		detach?.();
		detach = element && listen(element);
		if (element && element === stopped) drop(left());
		if (element) stopped = undefined;
		if (element && wanted) {
			if (ownerOf(element) === 'none') apply(element, wanted.options);
			else if (element.collaboration !== wanted.options) drop(heldBy(element));
		}
		refresh();
	});

	function ownerOf(element: SharedElement<O>): CollaborationOwner {
		const options = element.collaboration;
		if (!options) return element.collaborationState.active ? 'editor' : 'none';
		if (options === element[JOINED]) return 'join';
		return options === element[SHARED] ? 'editor' : 'prop';
	}
	/** Why this editor takes no join now. */
	const heldBy = (element: SharedElement<O>): Error =>
		new Error(ownerOf(element) === 'editor' ? BUSY_MESSAGE : COLLABORATION_PROP_MESSAGE);
	function apply(element: SharedElement<O>, options: O | null): void {
		if (options) element[JOINED] = options;
		else delete element[JOINED];
		element.collaboration = options;
	}
	/** Forgets the join, rejecting it when the room never opened. */
	function drop(reason: Error): void {
		const join = wanted;
		wanted = undefined;
		if (!join || join.settled) return;
		join.settled = true;
		join.reject(reason);
	}
	/**
	 * The joined room is gone from the property. While the editor stays on the page the user left; one
	 * that is being unmounted leaves the room too, and the next editor joins it again. Which of the
	 * two it is shows once the current task is done.
	 */
	function roomStopped(element: SharedElement<O>): void {
		if (stopped === element) return;
		stopped = element;
		const join = wanted;
		queueMicrotask(() => {
			if (wanted !== join || stopped !== element || !element.isConnected) return;
			drop(left());
			refresh();
		});
	}
	function listen(element: SharedElement<O>): () => void {
		const failed = (event: Event) => {
			const cause = errorOf(event);
			if (wanted && !wanted.settled && element.collaboration === wanted.options) {
				drop(cause);
				apply(element, null);
			} else if (
				!isUpdateRefusal(cause) &&
				!(element.collaboration && !element.collaborationState.active)
			)
				// Not about sharing: a file that could not be opened, say.
				return;
			error = cause;
			refresh();
		};
		element.addEventListener(COLLABORATION_CHANGE_EVENT, refresh);
		for (const name of ERROR_EVENTS) element.addEventListener(name, failed);
		return () => {
			element.removeEventListener(COLLABORATION_CHANGE_EVENT, refresh);
			for (const name of ERROR_EVENTS) element.removeEventListener(name, failed);
		};
	}
	function read(): EditorCollaborationState {
		const { element } = follower;
		const joining = wanted !== undefined && !wanted.settled;
		if (!element) return joining || error ? { ...OFF, joining, error } : OFF;
		const state = element.collaborationState;
		return {
			...state,
			mounted: true,
			joining,
			owner: ownerOf(element),
			peers: state.people.filter((person) => !person.self),
			error,
		};
	}
	function refresh(): void {
		const { element } = follower;
		if (element && wanted && element.collaboration !== wanted.options) {
			if (element.collaboration) drop(heldBy(element));
			else roomStopped(element);
		}
		const opened =
			wanted &&
			!wanted.settled &&
			element?.collaboration === wanted.options &&
			element.collaborationState.active
				? wanted
				: undefined;
		if (opened) opened.settled = true;
		const next = read();
		if (next.error !== snapshot.error || JSON.stringify(next) !== JSON.stringify(snapshot)) {
			snapshot = next;
			for (const listener of [...listeners]) listener();
		}
		opened?.resolve(snapshot);
	}

	return {
		subscribe(onChange) {
			listeners.add(onChange);
			return () => void listeners.delete(onChange);
		},
		getSnapshot: () => snapshot,
		follow: (target) => follower.follow(target),
		// The room stays: a panel that closes does not stop sharing. `leave` does.
		release: () => follower.follow(null),
		join(options) {
			if (stopped && stopped === follower.element) drop(left());
			stopped = undefined;
			if (wanted?.options === options) return wanted.promise;
			const { element } = follower;
			const owner = element ? ownerOf(element) : 'none';
			if (element && owner === 'join' && element.collaboration === options) {
				// Joined through another controller, or before this one was released.
				wanted = { ...startJoin(options), settled: element.collaborationState.active };
				if (wanted.settled) wanted.resolve(read());
				refresh();
				return wanted.promise;
			}
			if (element && (owner === 'prop' || owner === 'editor')) {
				error = heldBy(element);
				refresh();
				const refused = startJoin(options);
				refused.reject(error);
				return refused.promise;
			}
			drop(left());
			error = undefined;
			const join = startJoin(options);
			wanted = join;
			if (element) apply(element, options);
			refresh();
			return join.promise;
		},
		leave() {
			const had = wanted !== undefined;
			drop(left());
			error = undefined;
			const { element } = follower;
			const owner = element ? ownerOf(element) : 'none';
			const stops = owner === 'join' || owner === 'editor';
			if (element && stops) {
				delete element[JOINED];
				element.stopCollaboration();
			}
			refresh();
			return owner !== 'prop' && (stops || had);
		},
		reconnect() {
			const { element } = follower;
			if (!element?.collaborationState.active) return false;
			element.reconnectCollaboration();
			return true;
		},
	};
}
