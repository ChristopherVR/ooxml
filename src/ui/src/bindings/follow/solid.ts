// Solid's half of following an editor: an effect points the controller at an accessor, and its
// snapshot is a signal. Everything ends with the calling component or root.
import { createEffect, createSignal, onCleanup, untrack, type Accessor } from 'solid-js';
import type { FollowController } from './index';

export function createFollow<S>(
	controller: FollowController<S>,
	target: Accessor<unknown>,
): Accessor<S> {
	const [state, setState] = createSignal<S>(controller.getSnapshot());
	const stop = controller.subscribe(() => setState(() => controller.getSnapshot()));
	createEffect(() => {
		const next = target();
		untrack(() => controller.follow(next));
	});
	onCleanup(() => {
		stop();
		controller.release();
	});
	return state;
}
