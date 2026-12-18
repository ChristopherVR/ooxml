// Test support (for the tests that mount a component): a `$state` proxy, so a test can change the
// props of a mounted component the way a parent re-render would.
export function reactiveProps<T extends object>(initial: T): T {
	const props = $state(initial);
	return props;
}
/** One `$state.raw` value: replacing it updates the component, and its objects stay unproxied. */
export function rawState<T>(initial: T): { current: T } {
	let current = $state.raw(initial);
	return {
		get current() {
			return current;
		},
		set current(next) {
			current = next;
		},
	};
}
