/** Renders a component or runs a hook in a test, on React's own test API. */
import { act } from 'react';
import type { ReactElement } from 'react';
import { createRoot } from 'react-dom/client';

export { act };

export function render(element: ReactElement) {
	(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
	const container = document.body.appendChild(document.createElement('div'));
	const root = createRoot(container);
	const rerender = (next: ReactElement) => act(() => root.render(next));
	rerender(element);
	return {
		container,
		rerender,
		unmount() {
			act(() => root.unmount());
			container.remove();
		},
	};
}

export function renderHook<Result, Props>(use: (props: Props) => Result, initialProps: Props) {
	const result = {} as { current: Result };
	function Host({ props }: { props: Props }) {
		result.current = use(props);
		return null;
	}
	const { rerender, unmount } = render(<Host props={initialProps} />);
	return { result, rerender: (props: Props) => rerender(<Host props={props} />), unmount };
}
