// @vitest-environment happy-dom
import { markSlideOrigin } from 'ooxml-core/pptx';
import type { PptxSlide, TextSegment } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { NotesFieldSession, notesSlideIndex } from './notes-field-session';
import { rememberRoomSlides, withPendingNotes } from './pending-notes';

const slide = (notes: string, notesSegments?: TextSegment[], id = 's1') =>
	({ id, rId: id, slideNumber: 1, elements: [], notes, notesSegments }) as unknown as PptxSlide;

function open(from: PptxSlide, tag: 'div' | 'textarea' = 'div') {
	const field = document.createElement(tag);
	const session = new NotesFieldSession(() => {});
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

	it('keeps the number in the field whole when a collaborator changed it too', () => {
		const { field, session } = open(slide('Total 120 euro'), 'textarea');
		(field as HTMLTextAreaElement).value = 'Total 150 euro';
		session.read(field);
		expect(session.sync(slide('Our total: Total 125 euro'))).toBe(false);
		expect(session.take()!.text).toBe('Our total: Total 150 euro');
	});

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

	it('keeps a selected range, backwards too, and a caret that stands on the field itself', () => {
		const { field, session } = open(slide('One\nTwo'));
		document.body.append(field);
		field.tabIndex = 0;
		field.focus();
		const selection = document.getSelection()!;
		const textOf = (line: number) => {
			const walker = document.createTreeWalker(field.children[line]!, NodeFilter.SHOW_TEXT);
			return walker.nextNode()!;
		};
		const selected = () => [
			[...field.children].findIndex((line) => line.contains(selection.anchorNode)),
			selection.anchorOffset,
			[...field.children].findIndex((line) => line.contains(selection.focusNode)),
			selection.focusOffset,
		];
		selection.setBaseAndExtent(textOf(1), 2, textOf(0), 1);
		expect(session.sync(slide('Zero\nOne\nTwo'))).toBe(true);
		session.fill(field);
		expect(selected()).toStrictEqual([2, 2, 1, 1]);
		selection.setBaseAndExtent(field, 1, field, 1);
		expect(session.sync(slide('Zero\nOne\nTwo\nThree'))).toBe(true);
		session.fill(field);
		expect(selected()).toStrictEqual([1, 0, 1, 0]);
		field.remove();
	});

	it.each(['div', 'textarea'] as const)(
		'neither commits nor refills a %s while a word is composed, and does both after it',
		(tag) => {
			const field = document.createElement(tag);
			const settled: boolean[] = [];
			const session = new NotesFieldSession((asked) => settled.push(asked));
			session.sync(slide('Old'));
			session.fill(field);
			document.body.append(field);
			const type = (text: string) => {
				if (tag === 'textarea') (field as HTMLTextAreaElement).value = text;
				else field.innerHTML = `<div>${text}</div>`;
				session.read(field);
			};
			const shown = () =>
				tag === 'textarea' ? (field as HTMLTextAreaElement).value : field.textContent;
			field.dispatchEvent(new Event('compositionstart'));
			type('Old k');
			expect(session.sync(slide('Their Old'))).toBe(false);
			session.fill(field);
			expect(shown()).toBe('Old k');
			expect(session.take()).toBeUndefined();
			type('Old か');
			field.dispatchEvent(new Event('compositionend'));
			// The edit was asked for meanwhile, as by a blur: it is to be committed now.
			expect(settled).toStrictEqual([true]);
			expect(session.take()?.text).toBe('Their Old か');
			field.remove();
		},
	);

	it('shows what a collaborator typed once a composition is cancelled', () => {
		const { field, session } = open(slide('Old'), 'textarea');
		document.body.append(field);
		field.dispatchEvent(new Event('compositionstart'));
		expect(session.sync(slide('Their Old'))).toBe(false);
		field.dispatchEvent(new Event('compositionend'));
		expect((field as HTMLTextAreaElement).value).toBe('Their Old');
		expect(session.take()).toBeUndefined();
		field.remove();
	});

	it.each(['div', 'textarea'] as const)(
		'keeps a word composed in a %s out of the slide that came up meanwhile',
		(tag) => {
			const { field, session } = open(slide('Old'), tag);
			document.body.append(field);
			const show = (text: string) => {
				if (tag === 'textarea') (field as HTMLTextAreaElement).value = text;
				else field.innerHTML = `<div>${text}</div>`;
			};
			field.dispatchEvent(new Event('compositionstart'));
			show('Old k');
			session.read(field);
			const next = slide('Other', undefined, 's2');
			expect(session.leave(next)).toMatchObject({ text: 'Old k', slideId: 's1' });
			expect(session.sync(next)).toBe(true);
			session.fill(field);
			// The input method still puts its word where the caret was.
			show('Otherk');
			field.dispatchEvent(new InputEvent('input', { isComposing: true }));
			expect(session.read(field)).toBe(false);
			// Some browsers tell of the finished word before they end the composition.
			field.dispatchEvent(new InputEvent('input', { inputType: 'insertFromComposition' }));
			expect(session.read(field)).toBe(false);
			field.dispatchEvent(new Event('compositionend'));
			expect(session.take()).toBeUndefined();
			expect(tag === 'textarea' ? (field as HTMLTextAreaElement).value : field.textContent).toBe(
				'Other',
			);
			show('Other typed');
			field.dispatchEvent(new InputEvent('input'));
			session.read(field);
			expect(session.take()).toMatchObject({ text: 'Other typed', slideId: 's2' });
			field.remove();
		},
	);

	it('hands over what was composed when another slide comes up or the field is gone', () => {
		const { field, session } = open(slide('Old'), 'textarea');
		document.body.append(field);
		field.dispatchEvent(new Event('compositionstart'));
		(field as HTMLTextAreaElement).value = 'Old k';
		session.read(field);
		expect(session.leave(slide('Other', undefined, 's2'))).toMatchObject({
			text: 'Old k',
			slideId: 's1',
		});
		field.dispatchEvent(new Event('compositionstart'));
		(field as HTMLTextAreaElement).value = 'Old kk';
		session.read(field);
		field.remove();
		expect(session.take()?.text).toBe('Old kk');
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

describe('notes that are still being typed when the deck is saved', () => {
	const typed = (from: PptxSlide, text: string, tag: 'div' | 'textarea' = 'div') => {
		const opened = open(from, tag);
		document.body.append(opened.field);
		if (opened.field instanceof HTMLTextAreaElement) {
			opened.field.value = text;
		} else {
			opened.field.innerHTML = `<div>${text}</div>`;
		}
		opened.session.read(opened.field);
		return opened;
	};

	it.each(['div', 'textarea'] as const)('are saved from a %s and stay an edit', (tag) => {
		const [first, other] = [slide('Old'), slide('Other', undefined, 's2')];
		const { field, session } = typed(first, 'Newest', tag);
		const deck = [first, other];
		const saved = withPendingNotes(deck);
		expect(saved[0]!.notes).toBe('Newest');
		expect(saved[1]).toBe(other);
		expect(first.notes).toBe('Old');
		expect(session.take()?.text).toBe('Newest');
		expect(withPendingNotes(deck)).toBe(deck);
		field.remove();
	});

	it('are found from a copy of the slide made for the save', () => {
		const first = slide('Old');
		const { field } = typed(first, 'Newest');
		const copy = markSlideOrigin({ ...first, elements: [] }, first);
		expect(withPendingNotes([copy])[0]!.notes).toBe('Newest');
		field.remove();
	});

	it('include a word that is being composed', () => {
		const first = slide('Old');
		const { field, session } = open(first, 'textarea');
		document.body.append(field);
		field.dispatchEvent(new Event('compositionstart'));
		(field as HTMLTextAreaElement).value = 'Old に';
		session.read(field);
		expect(session.take()).toBeUndefined();
		expect(withPendingNotes([first])[0]!.notes).toBe('Old に');
		field.remove();
	});

	it('are left out of another deck with the same slide id, and once their field is gone', () => {
		const first = slide('Old');
		const { field } = typed(first, 'Newest');
		const otherDeck = [slide('Old')];
		expect(withPendingNotes(otherDeck)).toBe(otherDeck);
		field.remove();
		const deck = [first];
		expect(withPendingNotes(deck)).toBe(deck);
	});

	it('are carried into shared-room write-back slides without leaking to another room', () => {
		const roomA = {};
		const roomB = {};
		const first = slide('Old');
		rememberRoomSlides(roomA, [first]);
		const { field } = typed(first, 'Draft in room A');
		const serializedFromRoom = [slide('Old')];
		const withDraft = withPendingNotes(serializedFromRoom, roomA);
		expect(withDraft[0]!.notes).toBe('Draft in room A');
		// Another room with the same slide id does not see room A's draft.
		expect(withPendingNotes(serializedFromRoom, roomB)).toBe(serializedFromRoom);
		field.remove();
	});
});
