import { Injector, runInInjectionContext, signal } from '@angular/core';
import type { InputSignal } from '@angular/core';
import { expect, it, vi } from 'vitest';

import { NotesPageViewComponent } from './notes-page-view.component';
import type { NotesPageDeck } from './notes-page-view.component';

/** No Angular TestBed (see `vitest.config.ts`): the component is built directly. */
it('hands the deck to the shared notes page and routes its events', () => {
	const view = runInInjectionContext(
		Injector.create({ providers: [] }),
		() => new NotesPageViewComponent(),
	);
	const deck = signal<NotesPageDeck>({
		slides: [],
		slideIndex: 0,
		canvasSize: { width: 960, height: 540 },
		canEdit: true,
	});
	Object.assign(view, { deck: deck as unknown as InputSignal<NotesPageDeck> });
	deck.update((value) => ({ ...value, slideIndex: 2 }));
	expect(view['state']()).toMatchObject({ slideIndex: 2, canEdit: true, linkedContent: false });

	const notes = vi.spyOn(view.notesChange, 'emit');
	const objects = vi.spyOn(view.objectsChange, 'emit');
	const select = vi.spyOn(view.selectSlide, 'emit');
	const change = { slideIndex: 2, notes: 'New', segments: [{ text: 'New', style: {} }] };
	view['change'](new CustomEvent('notes-page-change', { detail: change }));
	const shapes = { slideIndex: 2, notesShapes: [] };
	view['objects'](new CustomEvent('notes-page-objects', { detail: shapes }));
	view['select'](new CustomEvent('notes-page-select', { detail: { slideIndex: 1 } }));
	expect(notes).toHaveBeenCalledExactlyOnceWith(change);
	expect(objects).toHaveBeenCalledExactlyOnceWith(shapes);
	expect(select).toHaveBeenCalledExactlyOnceWith(1);
});
