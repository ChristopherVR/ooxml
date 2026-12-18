// Vue's half of following an editor: a watcher points the controller at a template ref, and its
// snapshot is a readonly `shallowRef`. Everything ends with the calling scope.
import {
	onScopeDispose,
	shallowRef,
	toValue,
	watch,
	type MaybeRefOrGetter,
	type ShallowRef,
} from 'vue';
import type { FollowController } from './index';

export function useFollow<S>(
	controller: FollowController<S>,
	target: MaybeRefOrGetter<unknown>,
): Readonly<ShallowRef<S>> {
	const state = shallowRef(controller.getSnapshot()) as ShallowRef<S>;
	const stop = controller.subscribe(() => (state.value = controller.getSnapshot()));
	watch(
		() => toValue(target),
		(next) => controller.follow(next),
		{ immediate: true, flush: 'post' },
	);
	onScopeDispose(() => {
		stop();
		controller.release();
	});
	return state;
}
