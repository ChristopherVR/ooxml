// @vitest-environment happy-dom
import type { PptxSlide, TextSegment } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { NotesFieldSession, notesSlideIndex } from './notes-field-session';

const slide = (notes: string, notesSegments?: TextSegment[], id = 's1') =>
	({ id, rId: id, slideNumber: 1, elements: [], notes, notesSegments }) as unknown as PptxSlide;

function open(from: PptxSlide, tag: 'div' | 'textarea' = 'div') {
	const field = document.createElement(tag);
	const session = new NotesFieldSession();
	expect(session.sync(from)).toBe(true);
	session.fill(field);
	return { field, session };
}

/** What a binding does on blur. */
const blur = (session: NotesFieldSession, field: HTMLElement) => {
	session.read(field);
	return session.take();
};

describe('NotesFieldSession', () => {
	it.each(['div', 'textarea'] as const)('has nothing to commit from an untouched %s', (tag) => {
		const { field, session } = open(
			slide('Bold plain', [
				{ text: 'Bold', style: { bold: true, fontSize: 24 } },
				{ text: ' plain', style: {} },
			]),
			tag,
		);
		expect(blur(session, field)).toBeUndefined();
	});

	it('takes over notes changed elsewhere on the same slide, their format included', () => {
		const { field, session } = open(slide('Old'));
		expect(session.sync(slide('New'))).toBe(true);
		session.fill(field);
		expect(field.textContent).toBe('New');
		expect(session.sync(slide('New', [{ text: 'New', style: { bold: true } }]))).toBe(true);
		expect(session.sync(slide('New', [{ text: 'New', style: { bold: true } }]))).toBe(false);
	});

	it('commits an edit once, and does not refill on its echo but does on its undo', () => {
		const { field, session } = open(slide('Old'));
		field.innerHTML = '<div>Edited</div>';
		const edit = blur(session, field)!;
		expect(edit.text).toBe('Edited');
		expect(blur(session, field)).toBeUndefined();
		expect(
			session.sync(
				slide(
					edit.text,
					edit.segments.map((run) => ({ ...run })),
				),
			),
		).toBe(false);
		expect(session.sync(slide('Old'))).toBe(true);
	});

	it.each(['div', 'textarea'] as const)(
		'commits what was typed in a %s with what a collaborator typed meanwhile',
		(tag) => {
			const { field, session } = open(slide('Old'), tag);
			const type = (text: string) => {
				if (tag === 'textarea') (field as HTMLTextAreaElement).value = text;
				else field.innerHTML = `<div>${text}</div>`;
				session.read(field);
			};
			type('Old typing');
			expect(session.sync(slide('Their Old'))).toBe(false);
			const edit = session.take()!;
			expect(edit.text).toBe('Their Old typing');
			// More typing before the slide has the edit is still an addition to what the field shows.
			type('Old typing on');
			expect(session.sync(slide(edit.text, edit.segments))).toBe(false);
			const next = session.take()!;
			expect(next.text).toBe('Their Old typing on');
			expect(session.sync(slide(next.text, next.segments))).toBe(true);
			session.fill(field);
			expect(blur(session, field)).toBeUndefined();
			expect(session.text).toBe('Their Old typing on');
		},
	);

	it('keeps the caret in the words it was in when the notes are filled again', () => {
		const { field, session } = open(slide('One\nTwo'), 'textarea');
		document.body.append(field);
		field.focus();
		(field as HTMLTextAreaElement).setSelectionRange(5, 5);
		expect(session.sync(slide('Zero\nOne\nTwo'))).toBe(true);
		session.fill(field);
		expect((field as HTMLTextAreaElement).selectionStart).toBe(10);
		field.remove();
	});

	it('has nothing to commit once the typing was taken back', () => {
		const { field, session } = open(slide('Old'), 'textarea');
		(field as HTMLTextAreaElement).value = 'Old!';
		session.read(field);
		(field as HTMLTextAreaElement).value = 'Old';
		expect(blur(session, field)).toBeUndefined();
	});

	it('never commits an edit to another slide, nor a field it did not fill', () => {
		const { field, session } = open(slide('First'), 'textarea');
		(field as HTMLTextAreaElement).value = 'Typing';
		session.read(field);
		expect(session.sync(slide('Second', undefined, 's2'))).toBe(true);
		expect(session.take()).toBeUndefined();
		expect(session.read(document.createElement('div'))).toBe(false);
		expect(session.take()).toBeUndefined();
	});

	it('commits a list command once and shows it', () => {
		const { field, session } = open(slide('Point'));
		document.body.append(field);
		document.getSelection()?.selectAllChildren(field);
		session.command(field, 'bullet');
		expect(field.querySelector('[data-notes-marker]')).not.toBeNull();
		expect(session.take()?.segments[0]?.bulletInfo?.char).toBeTruthy();
		expect(blur(session, field)).toBeUndefined();
		field.remove();
	});

	it('ignores the order of keys in a style', () => {
		const { session } = open(slide('A', [{ text: 'A', style: { bold: true, italic: true } }]));
		expect(session.sync(slide('A', [{ style: { italic: true, bold: true }, text: 'A' }]))).toBe(
			false,
		);
	});

	it('hands over a pending edit with the slide it was typed on when another one comes up', () => {
		const { field, session } = open(slide('Old'), 'textarea');
		(field as HTMLTextAreaElement).value = 'Typed';
		session.read(field);
		expect(session.leave(slide('Old'))).toBeUndefined();
		const next = slide('Other', undefined, 's2');
		expect(session.leave(next)).toMatchObject({ text: 'Typed', slideId: 's1' });
		expect(session.leave(next)).toBeUndefined();
		expect(session.sync(next)).toBe(true);
		expect(session.text).toBe('Other');
	});

	it('drops a pending edit when another presentation comes up, also under the same slide id', () => {
		const { field, session } = open(slide('Old'), 'textarea');
		expect(session.leave(slide('Old'), 1)).toBeUndefined();
		session.sync(slide('Old'));
		session.fill(field);
		(field as HTMLTextAreaElement).value = 'Typed';
		session.read(field);
		const next = slide('Old');
		expect(session.leave(next, 2)).toBeUndefined();
		expect(session.sync(next)).toBe(true);
		expect(session.text).toBe('Old');
		expect(session.take()).toBeUndefined();
	});

	it('finds the slide of an edit by id, wherever it moved, or reports it gone', () => {
		const slides = [{ id: 'new' }, { id: 's1' }];
		expect(notesSlideIndex(slides, 's1', 0)).toBe(1);
		expect(notesSlideIndex(slides, 'deleted', 0)).toBe(-1);
		expect(notesSlideIndex(slides, undefined, 0)).toBe(0);
		expect(notesSlideIndex(slides, 1, 0)).toBe(1);
	});
});
