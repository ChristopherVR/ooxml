// @vitest-environment happy-dom
import type { PptxSlide } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';

import { useSlideNotes } from './useSlideNotes';

beforeAll(() => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
});

const mounted: { root: Root; target: HTMLElement }[] = [];
afterEach(() => {
	for (const { root, target } of mounted.splice(0)) {
		act(() => root.unmount());
		target.remove();
	}
});

const slide = (id: string, notes: string): PptxSlide =>
	({ id, rId: id, slideNumber: 1, elements: [], notes }) as PptxSlide;

type Result = ReturnType<typeof useSlideNotes>;

function mountHook(initial: PptxSlide) {
	const latest: { current?: Result } = {};
	const onUpdateNotes = vi.fn();
	function Harness({ active, deckLoad = 1 }: { active: PptxSlide; deckLoad?: number }) {
		latest.current = useSlideNotes({
			activeSlide: active,
			deckLoad,
			isExpanded: true,
			canEdit: true,
			onToggle: vi.fn(),
			onUpdateNotes,
		});
		return null;
	}
	const target = document.createElement('div');
	const root = createRoot(target);
	mounted.push({ root, target });
	act(() => root.render(<Harness active={initial} />));
	return {
		latest,
		onUpdateNotes,
		show: (active: PptxSlide, deckLoad?: number) =>
			act(() => root.render(<Harness active={active} deckLoad={deckLoad} />)),
	};
}

describe('useSlideNotes slide changes', () => {
	it('shows the notes of a slide again after editing it and visiting another slide', () => {
		const a = slide('a', 'Alpha');
		const b = slide('b', '');
		const { latest, show } = mountHook(a);
		expect(latest.current!.draft).toBe('Alpha');

		// The edit round-trips through the host: slide A now holds the saved text.
		const edited = slide('a', 'Alpha beta');
		act(() => {
			latest.current!.handlePlainChange({
				target: { value: 'Alpha beta' },
			} as React.ChangeEvent<HTMLTextAreaElement>);
		});
		act(() => latest.current!.handleBlur());
		show(edited);
		expect(latest.current!.draft).toBe('Alpha beta');

		show(b);
		expect(latest.current!.draft).toBe('');

		// Returning must re-seed from the slide, not keep slide B's draft because
		// the text equals the last value this editor saved.
		show(edited);
		expect(latest.current!.draft).toBe('Alpha beta');
	});
});

describe('useSlideNotes commits', () => {
	it('a blur without an edit commits nothing, after an undo or a format change elsewhere', () => {
		const { latest, onUpdateNotes, show } = mountHook(slide('a', 'Alpha'));
		act(() => {
			latest.current!.handlePlainChange({
				target: { value: 'Beta' },
			} as React.ChangeEvent<HTMLTextAreaElement>);
			latest.current!.handleBlur();
		});
		expect(onUpdateNotes).toHaveBeenCalledOnce();
		// The same text as last saved, made bold on the Notes Page.
		show({ ...slide('a', 'Beta'), notesSegments: [{ text: 'Beta', style: { bold: true } }] });
		expect(latest.current!.draftSegments[0]?.style.bold).toBe(true);
		act(() => latest.current!.handleBlur());
		show(slide('a', 'Alpha'));
		expect(latest.current!.draft).toBe('Alpha');
		act(() => latest.current!.handleBlur());
		expect(onUpdateNotes).toHaveBeenCalledOnce();
	});

	it('saves what is still pending to its own slide when another slide comes up', () => {
		const { latest, onUpdateNotes, show } = mountHook(slide('a', 'Alpha'));
		act(() => {
			latest.current!.handlePlainChange({
				target: { value: 'Beta' },
			} as React.ChangeEvent<HTMLTextAreaElement>);
		});
		show(slide('b', 'Other'));
		expect(onUpdateNotes).toHaveBeenCalledExactlyOnceWith('Beta', expect.any(Array), 'a');
		expect(latest.current!.draft).toBe('Other');
	});

	it('does not save what is pending into another presentation', () => {
		const { latest, onUpdateNotes, show } = mountHook(slide('a', 'Alpha'));
		act(() => {
			latest.current!.handlePlainChange({
				target: { value: 'Beta' },
			} as React.ChangeEvent<HTMLTextAreaElement>);
		});
		show(slide('a', 'Its own'), 2);
		act(() => latest.current!.handleBlur());
		expect(latest.current!.draft).toBe('Its own');
		expect(onUpdateNotes).not.toHaveBeenCalled();
	});

	it('keeps a line break typed at the end in the box', () => {
		const { latest } = mountHook(slide('a', 'Alpha'));
		act(() => {
			latest.current!.handlePlainChange({
				target: { value: 'Alpha\n' },
			} as React.ChangeEvent<HTMLTextAreaElement>);
		});
		expect(latest.current!.draft).toBe('Alpha\n');
	});

	it('a blur before the next render commits the edit, not the rendered draft', () => {
		const { latest, onUpdateNotes } = mountHook(slide('a', 'Alpha'));
		// Read the handlers once: a blur that lands before React re-renders still holds these.
		const { handlePlainChange, handleBlur } = latest.current!;
		act(() => {
			handlePlainChange({
				target: { value: 'Alpha beta' },
			} as React.ChangeEvent<HTMLTextAreaElement>);
			handleBlur();
		});
		expect(onUpdateNotes).toHaveBeenLastCalledWith('Alpha beta', expect.any(Array), 'a');
		expect(onUpdateNotes).toHaveBeenCalledTimes(1);
	});
});

describe('useSlideNotes in the plain box', () => {
	it('fills it, takes over changes with the caret in its words, and saves a composed word', () => {
		vi.useFakeTimers();
		const target = document.createElement('div');
		document.body.append(target);
		const root = createRoot(target);
		mounted.push({ root, target });
		const onUpdateNotes = vi.fn();
		function Box({ active }: { active: PptxSlide }) {
			const notes = useSlideNotes({
				activeSlide: active,
				deckLoad: 1,
				isExpanded: true,
				canEdit: true,
				onToggle: vi.fn(),
				onUpdateNotes,
			});
			const { setIsRichEditEnabled } = notes;
			React.useEffect(() => setIsRichEditEnabled(false), [setIsRichEditEnabled]);
			return notes.isRichEditEnabled ? null : (
				<textarea ref={notes.textareaRef} onChange={notes.handlePlainChange} />
			);
		}
		const show = (active: PptxSlide) => act(() => root.render(<Box active={active} />));
		try {
			show(slide('a', 'Alpha'));
			const box = target.querySelector('textarea')!;
			expect(box.value).toBe('Alpha');
			box.focus();
			box.setSelectionRange(2, 4);
			show(slide('a', 'Their Alpha'));
			expect([box.value, box.selectionStart, box.selectionEnd]).toStrictEqual([
				'Their Alpha',
				8,
				10,
			]);
			act(() => {
				box.dispatchEvent(new Event('compositionstart'));
				box.value = 'Their Alpha か';
			});
			show(slide('a', 'Their Alpha'));
			expect(box.value).toBe('Their Alpha か');
			act(() => {
				box.dispatchEvent(new Event('compositionend'));
				vi.runAllTimers();
			});
			expect(onUpdateNotes).toHaveBeenCalledOnce();
			expect(onUpdateNotes.mock.calls[0]![0]).toBe('Their Alpha か');
		} finally {
			vi.useRealTimers();
		}
	});
});
