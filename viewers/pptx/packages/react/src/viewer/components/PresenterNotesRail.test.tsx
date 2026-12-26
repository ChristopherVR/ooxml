import { translationsEn } from 'ooxml-ui/pptx/i18n';
// @vitest-environment happy-dom
/**
 * Two rules the rail keeps getting wrong when it is ported.
 *
 * Next must stay live on the last slide: PowerPoint's console advances from
 * there to the end-of-show screen and then out of the show, and three bindings
 * independently added `disabled={current >= slides.length - 1}`, stranding the
 * presenter on the final slide with the audience display still open. The rule
 * now lives in shared (`presenterNextDisabled`) and is asserted here.
 *
 * The next-slide preview must skip HIDDEN slides, because the show itself
 * skips them: a preview of a slide the deck will never present is worse than no
 * preview at all. That is `nextPresentedSlide`, and this pins that the rail
 * still routes through it.
 */
import type { PptxSlide } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';

vi.mock(import('../i18n/use-translation'), () => ({
	useTranslation: () => ({
		t: (key: string) => translationsEn[key] ?? key,
	}),
}));

// The preview renders a whole slide through ResizeObserver-driven scaling; the
// rail's contract is only WHICH slide it hands over, so stand in for it.
vi.mock(import('./ScaledSlidePreview'), () => ({
	ScaledSlidePreview: (props: { slide: PptxSlide }) => <div data-preview-slide={props.slide.id} />,
}));

const { PresenterNotesRail } = await import('./PresenterNotesRail');

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
});

afterEach(() => {
	act(() => {
		root.unmount();
	});
	container.remove();
});

function slide(id: string, hidden = false): PptxSlide {
	return { id, slideNumber: 1, elements: [], hidden } as unknown as PptxSlide;
}

function renderRail(
	slides: PptxSlide[],
	current: number,
	onUpdateNotes?: (notes: string) => void,
): void {
	act(() => {
		root.render(
			<PresenterNotesRail
				slides={slides}
				current={current}
				canvasSize={{ width: 960, height: 540 }}
				templateElements={[]}
				now={0}
				elapsed={0}
				onMove={() => undefined}
				{...(onUpdateNotes && { onUpdateNotes })}
			/>,
		);
	});
}

function navButton(id: string): HTMLButtonElement | null {
	return container.querySelector<HTMLButtonElement>(`[data-pptx-presenter-control="${id}"]`);
}

function previewedSlideId(): string | null {
	return (
		container.querySelector('[data-preview-slide]')?.getAttribute('data-preview-slide') ?? null
	);
}

describe('the presenter notes rail', () => {
	it('stores the notes on Escape, which leaves the field and not the show', () => {
		const onUpdateNotes = vi.fn();
		const onKey = vi.fn();
		renderRail([slide('a')], 0, onUpdateNotes);
		const field = container.querySelector('textarea')!;
		window.addEventListener('keydown', onKey);
		act(() => {
			field.focus();
			field.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
		});
		window.removeEventListener('keydown', onKey);
		expect(onUpdateNotes).toHaveBeenCalledOnce();
		expect(onKey).not.toHaveBeenCalled();
	});

	it('disables Previous only on the first slide', () => {
		renderRail([slide('a'), slide('b')], 0);
		expect(navButton('prev')?.disabled).toBeTruthy();

		renderRail([slide('a'), slide('b')], 1);
		const prev = navButton('prev');
		expect(prev).not.toBeNull();
		expect(prev?.disabled).toBeFalsy();
	});

	it('never disables Next, including on the last slide', () => {
		renderRail([slide('a'), slide('b')], 1);
		const next = navButton('next');
		expect(next).not.toBeNull();
		expect(next?.disabled).toBeFalsy();
	});

	it('previews the next slide the show will actually present', () => {
		renderRail([slide('a'), slide('b'), slide('c')], 0);
		expect(previewedSlideId()).toBe('b');
	});

	it('skips a hidden slide in the next-slide preview', () => {
		renderRail([slide('a'), slide('b', true), slide('c')], 0);
		expect(previewedSlideId()).toBe('c');
	});

	it('draws an equation in the notes as maths', () => {
		const run = (text: string) => ({ 'm:r': { 'm:t': text } });
		renderRail(
			[
				{
					...slide('a'),
					notes: 'If [Equation]',
					notesSegments: [
						{ text: 'If ', style: {} },
						{
							text: '[Equation]',
							style: { bold: true },
							equationXml: { 'm:oMath': { 'm:f': { 'm:num': run('a'), 'm:den': run('b') } } },
						},
					],
				},
			],
			0,
		);
		const notes = container.querySelector('[data-pptx-presenter-notes]');
		expect(notes?.textContent).toContain('If ab');
		expect(notes?.querySelector('mfrac')?.closest('span')?.style.fontWeight).toBe('bold');
	});

	it('says the presentation ends when every later slide is hidden', () => {
		renderRail([slide('a'), slide('b', true)], 0);
		expect(previewedSlideId()).toBeNull();
		expect(container.textContent).toContain(translationsEn['pptx.presenter.endOfPresentation']);
	});
});

describe('presenterNotesRail notes that are being typed', () => {
	const noted = (id: string, notes: string) => ({ ...slide(id), notes }) as PptxSlide;
	const onUpdateNotes = vi.fn();
	const renderNotes = (slides: PptxSlide[], current: number): HTMLTextAreaElement => {
		act(() => {
			root.render(
				<PresenterNotesRail
					slides={slides}
					current={current}
					canvasSize={{ width: 960, height: 540 }}
					templateElements={[]}
					now={0}
					elapsed={0}
					onMove={() => undefined}
					onUpdateNotes={onUpdateNotes}
				/>,
			);
		});
		return container.querySelector('textarea')!;
	};
	const type = (field: HTMLTextAreaElement, text: string) =>
		act(() => {
			Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value')!.set!.call(
				field,
				text,
			);
			field.dispatchEvent(new Event('input', { bubbles: true }));
		});

	it('hold back changes of others, and stay when the slide only gets another number', () => {
		const field = renderNotes([noted('a', 'Old')], 0);
		expect(field.hasAttribute('data-pptx-held-text')).toBe(false);
		type(field, 'Old and new');
		expect(field.hasAttribute('data-pptx-held-text')).toBe(true);
		renderNotes([noted('x', ''), noted('a', 'Old')], 1);
		expect(field.value).toBe('Old and new');
		act(() => void field.dispatchEvent(new FocusEvent('focusout', { bubbles: true })));
		expect(onUpdateNotes).toHaveBeenLastCalledWith('Old and new');
		expect(field.hasAttribute('data-pptx-held-text')).toBe(false);
	});

	it('give way to the notes of the slide that the show goes to', () => {
		const deck = [noted('a', 'First'), noted('b', 'Second')];
		type(renderNotes(deck, 0), 'Typed');
		const field = renderNotes(deck, 1);
		expect(field.value).toBe('Second');
		expect(field.hasAttribute('data-pptx-held-text')).toBe(false);
	});
});
