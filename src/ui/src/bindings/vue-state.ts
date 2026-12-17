// The Vue composable over a binding's state store, kept apart from the component factory.
import { onScopeDispose, shallowRef, watch, type Ref, type ShallowRef } from 'vue';
import { followStore, stateOf } from './state';

/**
 * Composable: the element's state through a template ref to a binding component, as a readonly
 * `shallowRef` that is `null` before mount and after unmount and follows ref replacement.
 * Products re-export it typed: `useWordState = (ref) => useBindingState<WordState>(ref)`.
 */
export function useBindingState<S>(target: Ref<unknown>): Readonly<ShallowRef<S | null>> {
	const state = shallowRef<S | null>(null);
	let stop = () => {};
	watch(
		() => stateOf<S>(target.value),
		(store) => {
			stop();
			stop = store ? followStore(store, (value) => (state.value = value)) : () => {};
			if (!store) state.value = null;
		},
		{ immediate: true, flush: 'post' },
	);
	onScopeDispose(() => stop());
	return state;
}
