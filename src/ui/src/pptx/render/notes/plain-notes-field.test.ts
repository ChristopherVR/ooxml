// @vitest-environment happy-dom
import type { PptxSlide, TextSegment } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it } from 'vitest';

import { NotesFieldSession } from './notes-field-session';

const run = (text: string): TextSegment => ({ text, style: {} });
const equation = (name: string): TextSegment => ({
	text: '[Equation]',
	style: {},
	equationXml: { 'm:oMath': { 'm:r': { 'm:t': name } } },
	equationSourceXml: { source: name },
});
const nameOf = ({ equationXml }: TextSegment): string | undefined =>
	(equationXml as { 'm:oMath'?: { 'm:r'?: { 'm:t'?: string } } } | undefined)?.['m:oMath']?.[
		'm:r'
	]?.['m:t'];
const slide = (id: string, notesSegments: TextSegment[]) =>
	({
		id,
		elements: [],
		notes: notesSegments.map(({ text }) => text).join(''),
		notesSegments,
	}) as unknown as PptxSlide;

/** A plain notes field, edited as a browser does: the value first, then the event. */
function open(segments: TextSegment[]) {
	const field = document.body.appendChild(document.createElement('textarea'));
	const session = new NotesFieldSession(() => {});
	session.sync(slide('s1', segments));
	session.fill(field);
	field.focus();
	field.addEventListener('input', () => session.read(field));
	const edit = (inputType: string, value: string, caret = value.length) => {
		field.value = value;
		field.setSelectionRange(caret, caret);
		field.dispatchEvent(new InputEvent('input', { inputType, bubbles: true }));
	};
	/** The event before an edit; false when the field did it itself. */
	const before = (inputType: string, start: number, end: number, data?: string) => {
		field.setSelectionRange(start, end);
		return field.dispatchEvent(
			new InputEvent('beforeinput', {
				inputType,
				bubbles: true,
				cancelable: true,
				...(data !== undefined && { data }),
			}),
		);
	};
	const notes = () =>
		session.segments
			.map((segment) => (segment.equationXml ? `<${nameOf(segment)}>` : segment.text))
			.join('');
	return { field, session, edit, before, notes };
}

afterEach(() => void document.body.replaceChildren());

describe('an equation in the plain notes field', () => {
	it('comes back with undo, and goes again with redo', () => {
		const { session, edit, notes } = open([run('If '), equation('x')]);
		edit('deleteContentBackward', '');
		expect(notes()).toBe('');
		edit('historyUndo', 'If [Equation]');
		expect(notes()).toBe('If <x>');
		expect(session.segments[1]).toHaveProperty('equationSourceXml', { source: 'x' });
		edit('historyRedo', '');
		expect(notes()).toBe('');
	});

	it('comes back when typing over it is undone', () => {
		const { edit, notes } = open([run('If '), equation('x'), run(' b')]);
		edit('insertText', 'q');
		edit('insertText', 'qq');
		edit('historyUndo', 'If [Equation] b', 15);
		expect(notes()).toBe('If <x> b');
	});

	it('comes back when letters typed in two places and its deletion are undone and done again', () => {
		const { edit, notes } = open([run('a '), equation('x'), run(' b')]);
		edit('insertText', '1a [Equation] b', 1);
		edit('insertText', '1a [Equation] b2', 16);
		edit('deleteContentBackward', '1a  b2', 3);
		edit('historyUndo', '1a [Equation] b2', 13);
		// The browser took the letters as two steps.
		edit('historyUndo', '1a [Equation] b', 15);
		edit('historyRedo', '1a [Equation] b2', 16);
		expect(notes()).toBe('1a <x> b2');
		edit('historyRedo', '1a  b2', 3);
		edit('historyUndo', '1a [Equation] b2', 13);
		expect(notes()).toBe('1a <x> b2');
	});

	it('stays when a browser undoes what was typed before it in pieces', () => {
		const { edit, notes } = open([equation('x')]);
		for (const typed of ['[', '[z', '[zq']) edit('insertText', `${typed}[Equation]`, typed.length);
		for (const left of ['[z', '[', '']) {
			edit('historyUndo', `${left}[Equation]`, left.length);
			expect(notes()).toBe(`${left}<x>`);
		}
		for (const typed of ['[', '[zq']) {
			edit('historyRedo', `${typed}[Equation]`, typed.length);
			expect(notes()).toBe(`${typed}<x>`);
		}
	});

	it('is not made of the same characters that were typed, also after undo and redo', () => {
		const { edit, notes } = open([run('If '), equation('x')]);
		edit('deleteContentBackward', '');
		edit('insertText', '[Equation]');
		expect(notes()).toBe('[Equation]');
		edit('historyUndo', '');
		edit('historyRedo', '[Equation]');
		expect(notes()).toBe('[Equation]');
	});

	it('moves with cut and paste', () => {
		const { field, session, edit, notes } = open([run('If '), equation('x'), run(' b')]);
		field.setSelectionRange(3, 13);
		field.dispatchEvent(new Event('cut', { bubbles: true }));
		edit('deleteByCut', 'If  b', 3);
		expect(notes()).toBe('If  b');
		edit('insertFromPaste', 'If  b[Equation]');
		expect(notes()).toBe('If  b<x>');
		expect(session.segments.at(-1)).toHaveProperty('equationSourceXml');
	});

	it('is copied as a whole, and not from what another page calls one', () => {
		const { field, edit, notes } = open([run('If '), equation('x')]);
		edit('insertFromPaste', '[Equation]If [Equation]', 10);
		expect(notes()).toBe('[Equation]If <x>');
		field.setSelectionRange(15, 17);
		field.dispatchEvent(new Event('copy', { bubbles: true }));
		expect([field.selectionStart, field.selectionEnd]).toEqual([13, 23]);
	});

	it('leaves the markup of its file behind when it is pasted into another slide', () => {
		const { field, session, edit, notes } = open([equation('x')]);
		field.select();
		field.dispatchEvent(new Event('copy', { bubbles: true }));
		session.sync(slide('s2', [run('To ')]));
		session.fill(field);
		edit('insertFromPaste', 'To [Equation]');
		expect(notes()).toBe('To <x>');
		expect(session.segments.at(-1)).not.toHaveProperty('equationSourceXml');
	});

	it('takes what is typed into it after it, letter by letter, in their order', () => {
		const { field, before, notes } = open([run('If '), equation('x'), run(' b')]);
		expect(before('insertText', 7, 7, 'a')).toBe(false);
		expect(field.value).toBe('If [Equation]a b');
		expect(field.selectionEnd).toBe(14);
		expect(notes()).toBe('If <x>a b');
		// The caret is out of it now, so the next letters are the browser's to type.
		expect(before('insertText', 14, 14, 'b')).toBe(true);
	});

	it.each([
		['backspace after it', 'deleteContentBackward', 13, 13],
		['delete before it', 'deleteContentForward', 3, 3],
		['a selection of a part of it', 'deleteContentBackward', 5, 8],
	])('goes as a whole with %s', (_name, inputType, start, end) => {
		const { field, before, notes } = open([run('If '), equation('x'), run(' b')]);
		expect(before(inputType, start, end)).toBe(false);
		expect(field.value).toBe('If  b');
		expect(notes()).toBe('If  b');
	});

	it('outlasts a word composed inside it', () => {
		const { field, edit, notes } = open([run('If '), equation('x'), run(' b')]);
		field.setSelectionRange(7, 7);
		field.dispatchEvent(new Event('compositionstart'));
		edit('insertCompositionText', 'If [Eqnuation] b', 8);
		expect(notes()).toBe('If <x>n b');
		edit('insertCompositionText', 'If [Eqにuation] b', 8);
		edit('insertCompositionText', 'If [Eq日本uation] b', 9);
		field.dispatchEvent(new Event('compositionend'));
		expect(notes()).toBe('If <x>日本 b');
		expect(field.value).toBe('If [Equation]日本 b');
		expect(field.selectionEnd).toBe(15);
	});
});
