// Angular's half of following an editor. This package imports no Angular, so a product passes the
// functions in: `{ signal, effect, untracked, inject, DestroyRef }` from its own `@angular/core`.
// Two copies of Angular in one page would otherwise each have their own injection context.
import type { FollowController } from './index';

/** The parts of `@angular/core` (19 or later) these helpers use. */
export interface AngularFollow {
	signal<T>(value: T): { (): T; set(value: T): void; asReadonly(): () => T };
	effect(run: () => void): unknown;
	untracked<T>(read: () => T): T;
	// oxlint-disable-next-line typescript/no-explicit-any -- Angular's own token and overload types.
	inject(token: any): any;
	DestroyRef: unknown;
}

/**
 * Follows `target()` (a `viewChild` signal) and returns the snapshot as a signal. Call it in an
 * injection context (a field initialiser); it ends with the component.
 */
export function injectFollow<S>(
	angular: AngularFollow,
	controller: FollowController<S>,
	target: () => unknown,
): () => S {
	const state = angular.signal(controller.getSnapshot());
	const stop = controller.subscribe(() => state.set(controller.getSnapshot()));
	angular.effect(() => {
		const next = target();
		angular.untracked(() => controller.follow(next));
	});
	(angular.inject(angular.DestroyRef) as { onDestroy(run: () => void): unknown }).onDestroy(() => {
		stop();
		controller.release();
	});
	return state.asReadonly();
}
