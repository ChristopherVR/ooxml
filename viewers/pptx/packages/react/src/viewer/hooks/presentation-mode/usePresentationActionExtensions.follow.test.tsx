// @vitest-environment happy-dom
/** "Last slide viewed" while others add, remove and move slides during the show. */
import type { ShowDeckChange } from 'ooxml-ui/pptx';
import { afterEach, expect, it, vi } from 'vitest';

import { act, renderHook } from '../../render.test-support';
import { usePresentationActionExtensions } from './usePresentationActionExtensions';

const mounted: (() => void)[] = [];
afterEach(() => mounted.splice(0).forEach((unmount) => unmount()));

function setup() {
	const navigate = vi.fn();
	const containerRef = { current: null };
	const hook = renderHook(
		({ index }: { index: number }) =>
			usePresentationActionExtensions({
				slides: [],
				customShows: [],
				activeCustomShowId: null,
				presentationSlideIndex: index,
				containerRef,
				endWithBlackSlide: true,
				onSetMode: () => undefined,
				setEndOfShowVisible: () => undefined,
			}),
		{ index: 0 },
	);
	mounted.push(hook.unmount);
	hook.result.current.bindNavigateToSlide(navigate);
	const change = (place: (index: number) => number | undefined, slideAt = place) => {
		act(() => hook.result.current.followSlides({ place, slideAt } as unknown as ShowDeckChange));
	};
	const show = (index: number) => hook.rerender({ index });
	return { navigate, change, show, hook };
}

it('goes back to the same slide when one came in before it', () => {
	const { navigate, change, show, hook } = setup();
	show(2);
	show(5);
	change((index) => index + 1);
	show(6);
	hook.result.current.onLastViewed();
	// Without the change the slide on screen counted as left, at its old place.
	expect(navigate).toHaveBeenCalledWith(3);
});

it('counts the next slide change again', () => {
	const { navigate, change, show, hook } = setup();
	show(2);
	change((index) => index + 1);
	show(3);
	show(4);
	hook.result.current.onLastViewed();
	expect(navigate).toHaveBeenCalledWith(3);
});

it('has none left when others removed it', () => {
	const { navigate, change, show, hook } = setup();
	show(2);
	show(1);
	change((index) => (index === 2 ? undefined : index));
	hook.result.current.onLastViewed();
	expect(navigate).not.toHaveBeenCalled();
});
