import {
	createDeckReplacement,
	createSaveProgressController,
	NEW_WHILE_SHARED_TOAST,
} from 'ooxml-ui/pptx';
import { expect, it, vi } from 'vitest';

import { createNewPresentation } from './open-file';
import type { PresentationLoader } from './presentation-loader.svelte';

function setup(
	deckLoading: boolean,
	dirty = false,
	protectedView = false,
	shared = false,
	override?: (templateId: string) => void,
) {
	const load = vi.fn(async () => undefined);
	const setSlides = vi.fn();
	const viewer = { setSlideCount: vi.fn(), first: vi.fn() };
	const onReplaced = vi.fn();
	const releaseDocument = vi.fn();
	const startNew = vi.fn();
	const notify = vi.fn();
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
		viewer,
		onReplaced,
		releaseDocument,
		startNew,
		notify,
		create: createNewPresentation({
			getOverride: () => override,
			loader,
			replacement,
			editor: { setSlides },
			viewer,
			autosave: { releaseDocument },
			isProtectedView: () => protectedView,
			isShared: () => shared,
			notify,
			startNew,
			onOpened: onReplaced,
		}),
	};
}

it('swaps the slides of a deck that has loaded', () => {
	const { create, load, setSlides, releaseDocument, startNew } = setup(false);
	create('blank');
	expect(setSlides).toHaveBeenCalledOnce();
	// The old slides reach their recovery copy before the document's name and key go.
	expect(releaseDocument.mock.invocationCallOrder[0]).toBeLessThan(
		startNew.mock.invocationCallOrder[0]!,
	);
	expect(startNew.mock.invocationCallOrder[0]).toBeLessThan(setSlides.mock.invocationCallOrder[0]!);
	expect(load).not.toHaveBeenCalled();
});

it('shows the first slide of the new presentation, whichever was open before', () => {
	const { create, setSlides, viewer } = setup(false);
	create('blank');
	expect(viewer.setSlideCount).toHaveBeenCalledExactlyOnceWith(setSlides.mock.calls[0]![0].length);
	expect(viewer.first).toHaveBeenCalledOnce();
	expect(viewer.setSlideCount.mock.invocationCallOrder[0]).toBeLessThan(
		viewer.first.mock.invocationCallOrder[0]!,
	);
});

it.each([
	['while the open deck is not whole', true, false],
	['when Protected View locks the open deck', false, true],
])('opens the new presentation like a file %s', async (_when, deckLoading, protectedView) => {
	const { create, load, setSlides, onReplaced, startNew } = setup(
		deckLoading,
		false,
		protectedView,
	);
	create('blank');
	await vi.waitFor(() => expect(load).toHaveBeenCalledExactlyOnceWith(expect.any(Uint8Array)));
	expect(onReplaced).toHaveBeenCalledOnce();
	expect(startNew).toHaveBeenCalledOnce();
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

it('only says why not in a shared session, without a question', () => {
	const { create, setSlides, releaseDocument, startNew, notify } = setup(false, true, false, true);
	create('blank');
	expect(notify).toHaveBeenCalledExactlyOnceWith(NEW_WHILE_SHARED_TOAST);
	expect(document.querySelector('office-ui-message-dialog')).toBeNull();
	for (const step of [releaseDocument, startNew, setSlides]) expect(step).not.toHaveBeenCalled();
});

it('leaves New to a host that opens it itself, also in a shared session', () => {
	const host = vi.fn();
	const { create, setSlides, notify } = setup(false, true, false, true, host);
	create('blank');
	expect(host).toHaveBeenCalledExactlyOnceWith('blank');
	expect(notify).not.toHaveBeenCalled();
	expect(setSlides).not.toHaveBeenCalled();
});
