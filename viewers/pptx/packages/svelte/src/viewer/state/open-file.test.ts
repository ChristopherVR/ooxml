import { expect, it, vi } from 'vitest';

import { createNewPresentation } from './open-file';
import type { PresentationLoader } from './presentation-loader.svelte';

function setup(deckLoading: boolean) {
	const load = vi.fn(async () => undefined);
	const setSlides = vi.fn();
	const onReplaced = vi.fn();
	const loader = { deckLoading, load } as unknown as PresentationLoader;
	return {
		load,
		setSlides,
		onReplaced,
		create: createNewPresentation(loader, { setSlides }, onReplaced),
	};
}

it('swaps the slides of a deck that has loaded', () => {
	const { create, load, setSlides } = setup(false);
	create('blank');
	expect(setSlides).toHaveBeenCalledOnce();
	expect(load).not.toHaveBeenCalled();
});

it('opens the new presentation like a file while the open deck is not whole', async () => {
	const { create, load, setSlides, onReplaced } = setup(true);
	create('blank');
	await vi.waitFor(() => expect(load).toHaveBeenCalledExactlyOnceWith(expect.any(Uint8Array)));
	expect(onReplaced).toHaveBeenCalledOnce();
	expect(setSlides).not.toHaveBeenCalled();
});
