// React's half of following an editor: one controller per component, pointed at a ref after each
// commit and read with `useSyncExternalStore`.
import { useLayoutEffect, useState, useSyncExternalStore, type RefObject } from 'react';
import type { FollowController } from './index';

/** A component's `ref`, or a handle or element the host already holds. */
export type ReactFollowTarget = RefObject<unknown> | object | null | undefined;

const resolve = (target: ReactFollowTarget): unknown =>
	target && 'current' in target ? target.current : target;

/**
 * Creates the controller once, keeps it on what `target` holds after every commit and returns it
 * with its snapshot. `beforeFollow` runs after each commit, before the target is read.
 */
export function useFollow<S, C extends FollowController<S>>(
	create: () => C,
	target: ReactFollowTarget,
	beforeFollow?: (controller: C) => void,
): { controller: C; state: S } {
	const [controller] = useState(create);
	// The ref fills during commit, so it is read in an effect. An unchanged target costs nothing.
	useLayoutEffect(() => {
		beforeFollow?.(controller);
		controller.follow(resolve(target));
	});
	// StrictMode runs this and then the effect above again, which follows the same target anew.
	useLayoutEffect(() => () => controller.release(), [controller]);
	const state = useSyncExternalStore(
		controller.subscribe,
		controller.getSnapshot,
		controller.getSnapshot,
	);
	return { controller, state };
}
