// @vitest-environment jsdom
import type { PptxSlide } from 'ooxml-core/pptx';
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';
import { loadOnDemand } from '../on-demand-loader';
import type { NotesPageViewState } from '../render';
import { definePptxNotesPage } from './notes-page';

definePptxNotesPage(customElements);
// The page paints its pictures with code of its own; a load left running breaks the next file.
beforeAll(
	async () => void (await Promise.all([loadOnDemand(), import('../dom/notes-page-artwork')])),
	120_000,
);

const slide = (id: string, notes: string): PptxSlide => ({
	id,
	rId: '',
	slideNumber: Number(id),
	elements: [],
	notes,
});
const base: NotesPageViewState = {
	slides: [slide('1', 'First notes'), slide('2', '')],
	slideIndex: 0,
	canvasSize: { width: 960, height: 540 },
	notesSize: { width: 720, height: 960 },
	canEdit: true,
};

/** A host that applies the view's requests the way every binding does. */
function mount(state: NotesPageViewState = base) {
	const view = document.createElement('pptx-ui-notes-page');
	const changes: unknown[] = [];
	const closed = vi.fn();
	view.addEventListener('notes-page-change', (event) => {
		const { slideIndex, notes, segments } = (event as CustomEvent).detail;
		changes.push({ slideIndex, notes });
		view.state = {
			...view.state!,
			slides: view.state!.slides.map((item, index) =>
				index === slideIndex ? { ...item, notes, notesSegments: segments } : item,
			),
		};
	});
	view.addEventListener('notes-page-select', (event) => {
		view.state = { ...view.state!, slideIndex: (event as CustomEvent).detail.slideIndex };
	});
	view.addEventListener('notes-page-close', closed);
	view.state = state;
	document.body.append(view);
	const $ = (selector: string) => view.shadowRoot!.querySelector<HTMLElement>(selector)!;
	const type = (text: string) => {
		$('.notes').innerHTML = text ? `<div>${text}</div>` : '';
		$('.notes').dispatchEvent(new Event('input', { bubbles: true }));
	};
	return { view, $, type, changes, closed };
}

beforeEach(() => void vi.useFakeTimers());
afterEach(() => {
	document.body.replaceChildren();
	vi.useRealTimers();
});

describe('pptx-ui-notes-page', () => {
	it('keeps notes being typed on their own slide when a collaborator adds one before it', async () => {
		const { view, $, type, changes } = mount();
		await view.updateComplete;
		type('Typed here');
		const [own] = view.state!.slides;
		view.state = {
			...view.state!,
			slides: [
				{ ...own!, id: 'new', notes: 'Theirs', notesSegments: undefined },
				...view.state!.slides,
			],
		};
		await view.updateComplete;
		expect(changes).toEqual([{ slideIndex: 1, notes: 'Typed here' }]);
		await view.updateComplete;
		expect($('.notes').textContent).toBe('Theirs');
		type('Last words');
		view.remove();
		expect(changes.at(-1)).toEqual({ slideIndex: 0, notes: 'Last words' });
	});

	it('shows the slide picture above its notes and disables what has no slide', () => {
		const { $ } = mount();
		expect($('.notes').textContent).toBe('First notes');
		expect($('.count').textContent).toBe('1 / 2');
		expect($('[data-action=previous]').hasAttribute('disabled')).toBe(true);
		expect(Number.parseFloat($('.slide').style.top)).toBeLessThan(
			Number.parseFloat($('.body').style.top),
		);
	});

	it('reports edited notes once typing pauses and keeps the caret in place', () => {
		const { $, type, changes } = mount();
		type('Edited');
		const typed = $('.notes').firstChild;
		expect(changes).toEqual([]);
		vi.runAllTimers();
		expect(changes).toEqual([{ slideIndex: 0, notes: 'Edited' }]);
		expect($('.notes').firstChild).toBe(typed);
	});

	it('reports pending notes for the slide they belong to before moving on', () => {
		const { $, type, changes, view } = mount();
		type('Kept');
		$('[data-action=next]').click();
		expect(changes).toEqual([{ slideIndex: 0, notes: 'Kept' }]);
		expect(view.state!.slideIndex).toBe(1);
		expect($('.notes').hasAttribute('data-empty')).toBe(true);
		vi.runAllTimers();
		expect(changes).toHaveLength(1);
		$('[data-action=previous]').click();
		expect($('.notes').textContent).toBe('Kept');
	});

	it('reports cleared notes with a run, so hosts replace the old ones', () => {
		const { type, view, closed } = mount();
		type('');
		document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
		expect(closed).toHaveBeenCalledOnce();
		expect(view.state!.slides[0]!.notes).toBe('');
		expect(view.state!.slides[0]!.notesSegments).toHaveLength(1);
	});

	it('follows an undo made outside the editor', () => {
		const { view, $, type } = mount();
		type('Edited');
		vi.runAllTimers();
		view.state = { ...view.state!, slides: base.slides };
		expect($('.notes').textContent).toBe('First notes');
	});

	it('is not editable in a read-only viewer', () => {
		const { $, type, changes } = mount({ ...base, canEdit: false });
		expect($('.notes').getAttribute('contenteditable')).toBe('false');
		type('Ignored');
		vi.runAllTimers();
		expect(changes).toEqual([]);
	});

	it('shows the editing placeholder only when the deck is editable', async () => {
		const editable = mount({ ...base, slideIndex: 1, canEdit: true });
		expect(editable.$('.notes').hasAttribute('data-empty')).toBe(true);
		expect(editable.$('.notes').getAttribute('data-placeholder')).toBe('Click to add notes');

		const translate = (key: string) =>
			key === 'pptx.notes.clickToAddNotes' ? 'Add slide notes' : key;
		const readOnly = mount({ ...base, slideIndex: 1, canEdit: false, translate });
		expect(readOnly.$('.notes').hasAttribute('data-empty')).toBe(true);
		expect(readOnly.$('.notes').getAttribute('aria-readonly')).toBe('true');
		expect(readOnly.$('.notes').getAttribute('contenteditable')).toBe('false');
		expect(readOnly.$('.notes').hasAttribute('data-placeholder')).toBe(false);

		readOnly.view.state = { ...readOnly.view.state!, canEdit: true };
		await readOnly.view.updateComplete;
		expect(readOnly.$('.notes').getAttribute('data-placeholder')).toBe('Add slide notes');

		readOnly.view.state = { ...readOnly.view.state!, canEdit: false };
		await readOnly.view.updateComplete;
		expect(readOnly.$('.notes').hasAttribute('data-placeholder')).toBe(false);
	});

	it('keeps keys away from the canvas but turns pages', () => {
		const { $, view } = mount();
		const seen = vi.fn();
		document.body.addEventListener('keydown', seen);
		$('.notes').dispatchEvent(
			new KeyboardEvent('keydown', { key: 'Delete', bubbles: true, composed: true }),
		);
		$('.notes').dispatchEvent(
			new KeyboardEvent('keydown', { key: 'PageDown', bubbles: true, composed: true }),
		);
		document.body.removeEventListener('keydown', seen);
		expect(seen).not.toHaveBeenCalled();
		expect(view.state!.slideIndex).toBe(1);
	});

	it('keeps keys pressed on its header, or with nothing focused, away from the slide behind', () => {
		const { $, view } = mount();
		const seen = vi.fn();
		document.addEventListener('keydown', seen);
		const press = (target: HTMLElement, key: string, init: KeyboardEventInit = {}) =>
			target.dispatchEvent(
				new KeyboardEvent('keydown', { key, bubbles: true, composed: true, ...init }),
			);
		for (const target of [$('[data-action="next"]'), document.body]) {
			press(target, 'Delete');
		}
		expect(seen).not.toHaveBeenCalled();
		// Outside a text field, Undo is the editor's: moved objects come back with it.
		press($('[data-action="next"]'), 'z', { ctrlKey: true });
		expect(seen).toHaveBeenCalledOnce();
		seen.mockClear();
		press(document.body, 'PageDown');
		expect(view.state!.slideIndex).toBe(1);
		press(document.body, 's', { ctrlKey: true });
		expect(seen).toHaveBeenCalledOnce();
		const field = document.body.appendChild(document.createElement('input'));
		press(field, 'Delete');
		view.remove();
		press(document.body, 'Delete');
		expect(seen).toHaveBeenCalledTimes(3);
		document.removeEventListener('keydown', seen);
	});

	it('leaves the keys to an equation dialog above it', async () => {
		const { view, closed } = mount();
		await view.updateComplete;
		const seen = vi.fn();
		document.addEventListener('keydown', seen);
		const press = (key: string) =>
			document.body.dispatchEvent(
				new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }),
			);
		view.setAttribute('data-under-dialog', '');
		expect(press('Escape')).toBe(true);
		expect(press('PageDown')).toBe(true);
		expect(seen).toHaveBeenCalledTimes(2);
		expect(closed).not.toHaveBeenCalled();
		expect(view.state!.slideIndex).toBe(0);
		view.removeAttribute('data-under-dialog');
		press('Escape');
		expect(closed).toHaveBeenCalledOnce();
		document.removeEventListener('keydown', seen);
	});

	it('reports pending notes on request', () => {
		const { type, view, changes } = mount();
		type('Last words');
		view.commitNotes();
		expect(changes).toEqual([{ slideIndex: 0, notes: 'Last words' }]);
	});

	it('marks near-white runs on a white page without changing their colour', () => {
		const slides = [
			{
				...base.slides[0]!,
				notesSegments: [
					{ text: 'pale', style: { color: '#ffffff' } },
					{ text: 'red', style: { color: '#c00000' } },
				],
			},
		];
		const { $ } = mount({ ...base, slides });
		const [pale, red] = [...$('.notes').querySelectorAll<HTMLElement>('span')];
		expect(pale!.hasAttribute('data-faint')).toBe(true);
		expect(pale!.style.color).toBe('rgb(255, 255, 255)');
		expect(red!.hasAttribute('data-faint')).toBe(false);
	});
});
