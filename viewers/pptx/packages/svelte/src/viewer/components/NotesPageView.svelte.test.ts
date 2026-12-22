import { flushSync, mount, unmount } from 'svelte';
import { expect, it, vi } from 'vitest';

import NotesPageView from './NotesPageView.svelte';

it('hands the deck to the shared notes page and routes its three events', () => {
	const target = document.body.appendChild(document.createElement('div'));
	const onnotes = vi.fn();
	const onselectslide = vi.fn();
	const onclose = vi.fn();
	const instance = mount(NotesPageView, {
		target,
		props: {
			deck: { slides: [], slideIndex: 0, canvasSize: { width: 960, height: 540 }, canEdit: true },
			onnotes,
			onselectslide,
			onclose,
		},
	});
	flushSync();
	const view = target.querySelector('pptx-ui-notes-page')!;
	expect(view.state).toMatchObject({ slideIndex: 0, canEdit: true });
	const segments = [{ text: 'New', style: {} }];
	view.dispatchEvent(
		new CustomEvent('notes-page-change', { detail: { slideIndex: 0, notes: 'New', segments } }),
	);
	view.dispatchEvent(new CustomEvent('notes-page-select', { detail: { slideIndex: 1 } }));
	view.dispatchEvent(new CustomEvent('notes-page-close'));
	expect(onnotes).toHaveBeenCalledExactlyOnceWith('New', segments, 0);
	expect(onselectslide).toHaveBeenCalledExactlyOnceWith(1);
	expect(onclose).toHaveBeenCalledOnce();
	void unmount(instance);
	target.remove();
});

it('reports notes still being typed when the viewer takes the page away', async () => {
	const target = document.body.appendChild(document.createElement('div'));
	const onnotes = vi.fn();
	const deck = {
		slides: [{ id: 's1', rId: 'rId1', slideNumber: 1, elements: [] }],
		slideIndex: 0,
		canvasSize: { width: 960, height: 540 },
		canEdit: true,
	};
	const instance = mount(NotesPageView, {
		target,
		props: { deck, onnotes, onselectslide: vi.fn(), onclose: vi.fn() },
	});
	flushSync();
	const view = target.querySelector('pptx-ui-notes-page')!;
	// What the page shows loads when it first opens.
	await vi.waitFor(() => expect(view.shadowRoot!.querySelector('.notes')).not.toBeNull(), 60_000);
	const editor = view.shadowRoot!.querySelector('.notes')!;
	editor.innerHTML = '<div>Last words</div>';
	editor.dispatchEvent(new Event('input', { bubbles: true }));
	await unmount(instance);
	expect(onnotes).toHaveBeenCalledExactlyOnceWith('Last words', expect.anything(), 0);
	target.remove();
}, 90_000);
