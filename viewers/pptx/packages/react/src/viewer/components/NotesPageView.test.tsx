// @vitest-environment happy-dom
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { expect, it, vi } from 'vitest';

import { NotesPageView } from './NotesPageView';

const state = { slides: [], slideIndex: 0, canvasSize: { width: 960, height: 540 }, canEdit: true };

it('hands the deck to the shared notes page and routes its three events', () => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	const container = document.body.appendChild(document.createElement('div'));
	const root = createRoot(container);
	const onUpdateNotes = vi.fn();
	const onSelectSlide = vi.fn();
	const onClose = vi.fn();
	const render = (slideIndex: number) =>
		act(() =>
			root.render(
				<NotesPageView
					state={{ ...state, slideIndex }}
					onUpdateNotes={onUpdateNotes}
					onSelectSlide={onSelectSlide}
					onClose={onClose}
				/>,
			),
		);
	render(0);
	render(2);
	const view = container.querySelector('pptx-ui-notes-page')!;
	expect(view.state).toMatchObject({ slideIndex: 2, canEdit: true, linkedContent: false });
	const segments = [{ text: 'New', style: {} }];
	view.dispatchEvent(
		new CustomEvent('notes-page-change', { detail: { slideIndex: 2, notes: 'New', segments } }),
	);
	view.dispatchEvent(new CustomEvent('notes-page-select', { detail: { slideIndex: 1 } }));
	view.dispatchEvent(new CustomEvent('notes-page-close'));
	expect(onUpdateNotes).toHaveBeenCalledExactlyOnceWith('New', segments, 2);
	expect(onSelectSlide).toHaveBeenCalledExactlyOnceWith(1);
	expect(onClose).toHaveBeenCalledOnce();
	act(() => root.unmount());
	container.remove();
	globalThis.IS_REACT_ACT_ENVIRONMENT = false;
});

it('reports notes still being typed when the viewer takes the page away', async () => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	const container = document.body.appendChild(document.createElement('div'));
	const root = createRoot(container);
	const onUpdateNotes = vi.fn();
	const deck = {
		slides: [{ id: 's1', rId: 'rId1', slideNumber: 1, elements: [] }],
		slideIndex: 0,
		canvasSize: { width: 960, height: 540 },
		canEdit: true,
	};
	act(() =>
		root.render(
			<NotesPageView
				state={deck}
				onUpdateNotes={onUpdateNotes}
				onSelectSlide={vi.fn()}
				onClose={vi.fn()}
			/>,
		),
	);
	const view = container.querySelector('pptx-ui-notes-page')!;
	// What the page shows loads when it first opens.
	await vi.waitFor(() => expect(view.shadowRoot!.querySelector('.notes')).not.toBeNull(), 60_000);
	const editor = view.shadowRoot!.querySelector('.notes')!;
	editor.innerHTML = '<div>Last words</div>';
	editor.dispatchEvent(new Event('input', { bubbles: true }));
	act(() => root.render(null));
	expect(onUpdateNotes).toHaveBeenCalledExactlyOnceWith('Last words', expect.anything(), 0);
	act(() => root.unmount());
	container.remove();
	globalThis.IS_REACT_ACT_ENVIRONMENT = false;
}, 90_000);
