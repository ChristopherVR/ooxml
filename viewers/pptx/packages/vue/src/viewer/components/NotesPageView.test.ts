import { mount } from '@vue/test-utils';
import { expect, it, vi } from 'vitest';

import NotesPageView from './NotesPageView.vue';

it('hands the deck to the shared notes page and routes its events', async () => {
	const wrapper = mount(NotesPageView, {
		props: {
			deck: { slides: [], slideIndex: 0, canvasSize: { width: 960, height: 540 }, canEdit: true },
		},
	});
	const view = wrapper.element as HTMLElementTagNameMap['pptx-ui-notes-page'];
	await wrapper.setProps({ deck: { ...wrapper.props('deck'), slideIndex: 2 } });
	expect(view.state).toMatchObject({ slideIndex: 2, canEdit: true, linkedContent: false });
	const segments = [{ text: 'New', style: {} }];
	view.dispatchEvent(
		new CustomEvent('notes-page-change', { detail: { slideIndex: 2, notes: 'New', segments } }),
	);
	const notesShapes = [{ id: 'notes-added-1', type: 'text', x: 1, y: 2, width: 3, height: 4 }];
	view.dispatchEvent(
		new CustomEvent('notes-page-objects', { detail: { slideIndex: 2, notesShapes } }),
	);
	view.dispatchEvent(new CustomEvent('notes-page-select', { detail: { slideIndex: 1 } }));
	view.dispatchEvent(new CustomEvent('notes-page-close'));
	expect(wrapper.emitted('notes')).toStrictEqual([['New', segments, 2]]);
	expect(wrapper.emitted('objects')).toStrictEqual([[2, notesShapes]]);
	expect(wrapper.emitted('select')).toStrictEqual([[1]]);
	expect(wrapper.emitted('close')).toHaveLength(1);
	wrapper.unmount();
});

it('reports notes still being typed when the viewer takes the page away', async () => {
	const deck = {
		slides: [{ id: 's1', rId: 'rId1', slideNumber: 1, elements: [] }],
		slideIndex: 0,
		canvasSize: { width: 960, height: 540 },
		canEdit: true,
	};
	const onNotes = vi.fn();
	const wrapper = mount(NotesPageView, { props: { deck, onNotes }, attachTo: document.body });
	const view = wrapper.element as HTMLElementTagNameMap['pptx-ui-notes-page'];
	// What the page shows loads when it first opens.
	await vi.waitFor(() => expect(view.shadowRoot!.querySelector('.notes')).not.toBeNull(), 60_000);
	const editor = view.shadowRoot!.querySelector('.notes')!;
	editor.innerHTML = '<div>Last words</div>';
	editor.dispatchEvent(new Event('input', { bubbles: true }));
	wrapper.unmount();
	expect(onNotes).toHaveBeenCalledExactlyOnceWith('Last words', expect.anything(), 0);
}, 90_000);
