import { createDeckReplacement, createSaveProgressController } from 'ooxml-ui/pptx';
import { expect, it, vi } from 'vitest';

import { createNewPresentation } from './open-file';
import type { PresentationLoader } from './presentation-loader.svelte';

function setup(deckLoading: boolean, dirty = false) {
	const load = vi.fn(async () => undefined);
	const setSlides = vi.fn();
	const onReplaced = vi.fn();
	const loader = { deckLoading, load } as unknown as PresentationLoader;
	const replacement = createDeckReplacement({
		isDirty: () => dirty,
		saves: createSaveProgressController(),
		dialog: () => ({ t: (key) => key }),
		onError: vi.fn(),
	});
	return {
		load,
		setSlides,
		onReplaced,
		create: createNewPresentation(loader, replacement, { setSlides }, onReplaced),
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

it('asks first when the deck has unsaved changes', async () => {
	const { create, setSlides } = setup(false, true);
	const answer = (button: string) =>
		document
			.querySelector('office-ui-message-dialog')!
			.shadowRoot!.querySelector<HTMLButtonElement>(`button.${button}`)!
			.click();
	create('blank');
	answer('cancel');
	await vi.waitFor(() => expect(document.querySelector('office-ui-message-dialog')).toBeNull());
	await new Promise((resolve) => setTimeout(resolve, 0));
	expect(setSlides).not.toHaveBeenCalled();
	create('blank');
	answer('confirm');
	await vi.waitFor(() => expect(setSlides).toHaveBeenCalledOnce());
});
