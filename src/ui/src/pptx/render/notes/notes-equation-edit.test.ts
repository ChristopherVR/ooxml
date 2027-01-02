// @vitest-environment happy-dom
import {
	convertLatexToOmml,
	convertOmmlToLatex,
	getOmmlMathColor,
	getOmmlMathFontSize,
} from 'ooxml-core/math';
import type { PptxSlide, TextSegment } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { notesEquationHintKey } from './notes-editor';
import { NotesEquationDialog } from './notes-equation-dialog';
import { replaceEquation } from './notes-equation-edit';
import { NotesFieldSession } from './notes-field-session';
import type { NotesEdit } from './notes-field-session';

const omml = (latex: string) => ({
	'm:oMath': (convertLatexToOmml(latex)['m:oMathPara'] as Record<string, unknown>)['m:oMath'],
});
const equation = (latex: string): TextSegment => ({
	text: '[Equation]',
	style: {},
	equationXml: omml(latex),
	equationSourceXml: { source: latex },
});
const run = (text: string): TextSegment => ({ text, style: {} });
const BREAK: TextSegment = { text: '\n', style: {}, isParagraphBreak: true };
const slide = (id: string, notesSegments: TextSegment[]) =>
	({
		id,
		elements: [],
		notes: notesSegments.map(({ text }) => text).join(''),
		notesSegments,
	}) as unknown as PptxSlide;
const shown = (segments: readonly TextSegment[] | undefined) =>
	segments
		?.map(({ text, equationXml }) => (equationXml ? `<${convertOmmlToLatex(equationXml)}>` : text))
		.join('');

/** A viewer whose notes field shows `segments`, and its equation dialog. */
function open(segments: TextSegment[]) {
	const root = document.body.appendChild(document.createElement('div'));
	const field = root.appendChild(document.createElement('div'));
	field.setAttribute('contenteditable', 'true');
	const edits: NotesEdit[] = [];
	const session: NotesFieldSession = new NotesFieldSession((asked) => {
		const edit = asked ? session.take() : undefined;
		if (edit) edits.push(edit);
	});
	session.sync(slide('s1', segments));
	session.fill(field);
	const dialog = new NotesEquationDialog();
	const ask = vi.fn<(omml: unknown) => boolean | void>();
	dialog.attach(root, ask);
	const pieces = () => field.querySelectorAll<HTMLElement>('[contenteditable="false"]');
	return { root, field, edits, session, dialog, ask, pieces };
}

/** Put the caret into paragraph `line`, at the `offset`th of what it has. */
const caret = (field: HTMLElement, line: number, offset: number) =>
	getSelection()!.collapse(field.children[line]!, offset);

function paste(field: HTMLElement, html: string, text = '') {
	const data: Record<string, string> = { 'text/html': html, 'text/plain': text };
	const event = new Event('paste', { bubbles: true, cancelable: true });
	Object.defineProperty(event, 'clipboardData', {
		value: { getData: (type: string) => data[type] ?? '' },
	});
	field.dispatchEvent(event);
	return event.defaultPrevented;
}

const doubleClick = (piece: HTMLElement | undefined) =>
	piece!.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true }));
const press = (field: HTMLElement, init: KeyboardEventInit) => {
	const event = new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init });
	field.dispatchEvent(event);
	return event.defaultPrevented;
};

afterEach(() => {
	getSelection()?.removeAllRanges();
	document.body.replaceChildren();
});

describe('an equation in the notes field', () => {
	it('opens the dialog on a double click, and is replaced by its answer in one edit', () => {
		const { edits, dialog, ask, pieces } = open([
			run('If '),
			equation('x'),
			run(' or '),
			equation('x'),
			run('.'),
		]);
		doubleClick(pieces()[1]);
		expect(convertOmmlToLatex(ask.mock.lastCall![0])).toBe('x');
		expect(dialog.submit(convertLatexToOmml('y^2'))).toBe(true);
		expect(edits).toHaveLength(1);
		expect(shown(edits[0]!.segments)).toBe('If <x> or <y^{2}>.');
		// The markup that it had in the file would win over it on save.
		const [kept, changed] = edits[0]!.segments.filter(({ equationXml }) => equationXml);
		expect(kept).toHaveProperty('equationSourceXml');
		expect(changed).not.toHaveProperty('equationSourceXml');
		expect(changed!.equationXml).toHaveProperty('m:oMath');
		// The next answer is for the slide.
		expect(dialog.submit(convertLatexToOmml('z'))).toBe(false);
	});

	it('opens with F2 next to it, and with Alt+= for a new one at the caret', () => {
		const { field, edits, dialog, ask } = open([run('If '), equation('x')]);
		const line = field.firstElementChild!;
		getSelection()!.collapse(line, line.childNodes.length);
		expect(press(field, { key: 'F2' })).toBe(true);
		expect(ask).toHaveBeenCalledOnce();
		dialog.clear();

		getSelection()!.collapse(field, 0);
		expect(press(field, { key: 'F2' })).toBe(false);
		expect(press(field, { key: '=', altKey: true })).toBe(true);
		expect(ask).toHaveBeenLastCalledWith(undefined);
		dialog.submit(convertLatexToOmml('a+b'));
		expect(edits).toHaveLength(1);
		expect(shown(edits[0]!.segments)).toBe('<a+b>If <x>');
	});

	it.each<[string, TextSegment[], number, number, string]>([
		['at the end of a paragraph', [run('abc'), BREAK, run('def')], 0, 1, 'abc<z>\ndef'],
		['at the start of one', [run('abc'), BREAK, run('def')], 1, 0, 'abc\n<z>def'],
		['in an empty one', [run('abc'), BREAK, BREAK, run('def')], 1, 0, 'abc\n<z>\ndef'],
		['in empty notes', [run('')], 0, 0, '<z>'],
		['beside another', [run('a'), equation('x')], 0, 2, 'a<x><z>'],
	])('is added %s, with the caret after it', (_name, segments, line, offset, expected) => {
		const { field, edits, dialog, ask, pieces } = open(segments);
		if (field.children[line]) caret(field, line, offset);
		else getSelection()!.collapse(field, 0);
		press(field, { key: '=', altKey: true });
		expect(ask).toHaveBeenCalledExactlyOnceWith(undefined);
		dialog.submit(convertLatexToOmml('z'));
		expect(edits).toHaveLength(1);
		expect(shown(edits[0]!.segments)).toBe(expected);
		const added = [...pieces()].at(-1)!;
		const { focusNode, focusOffset } = getSelection()!;
		expect(added.contains(focusNode)).toBe(false);
		expect(focusNode!.childNodes[focusOffset - 1]).toBe(added);
	});

	it('is changed by Alt+= only when it is what is selected', () => {
		const { field, ask, dialog } = open([run('If '), equation('x'), run(' b')]);
		const line = field.firstElementChild!;
		getSelection()!.setBaseAndExtent(line, 1, line, 2);
		press(field, { key: '=', altKey: true });
		expect(convertOmmlToLatex(ask.mock.lastCall![0] as Record<string, unknown>)).toBe('x');
		dialog.clear();
		getSelection()!.setBaseAndExtent(line, 0, line, 2);
		press(field, { key: '=', altKey: true });
		expect(ask).toHaveBeenLastCalledWith(undefined);
	});

	it('gives the place back when the dialog is closed without an answer', () => {
		const { root, field, edits, dialog } = open([run('If '), equation('x'), run(' b')]);
		field.tabIndex = 0;
		caret(field, 0, 2);
		press(field, { key: 'F2' });
		const input = root.appendChild(document.createElement('input'));
		input.focus();
		getSelection()!.removeAllRanges();
		dialog.clear();
		expect(document.activeElement).toBe(field);
		expect(getSelection()!.focusNode).toBe(field.firstElementChild);
		expect(getSelection()!.focusOffset).toBe(2);
		expect(edits).toHaveLength(0);
	});

	it('is not waited for in a viewer without the dialog', () => {
		const { field, dialog, ask } = open([equation('x')]);
		ask.mockReturnValue(false);
		caret(field, 0, 1);
		press(field, { key: 'F2' });
		expect(ask).toHaveBeenCalledOnce();
		expect(field.hasAttribute('data-under-dialog')).toBe(false);
		expect(dialog.submit(convertLatexToOmml('y'))).toBe(false);
	});

	it.each<[string, TextSegment[], string]>([
		['changed', [run('New '), equation('w')], 'New <y>'],
		['moved', [run('Much longer '), equation('x'), run('!')], 'Much longer <y>!'],
		['deleted', [run('If ')], 'If <y>'],
	])('gets the answer also when it was %s meanwhile', (_name, now, expected) => {
		const { field, session, dialog, pieces } = open([run('If '), equation('x')]);
		doubleClick(pieces()[0]);
		session.sync(slide('s1', now));
		session.fill(field);
		dialog.submit(convertLatexToOmml('y'));
		session.read(field);
		expect(shown(session.segments)).toBe(expected);
	});

	it('is left alone when another slide is up by the time of the answer', () => {
		const { field, edits, session, dialog, pieces } = open([equation('x')]);
		doubleClick(pieces()[0]);
		session.sync(slide('s2', [run('Other')]));
		session.fill(field);
		expect(dialog.submit(convertLatexToOmml('y'))).toBe(true);
		expect(edits).toHaveLength(0);
		expect(field.textContent).toBe('Other');
	});

	it('cannot be changed in notes that cannot', () => {
		const { field, ask, pieces } = open([equation('x')]);
		field.setAttribute('contenteditable', 'false');
		doubleClick(pieces()[0]);
		expect(ask).not.toHaveBeenCalled();
	});

	it('comes from a web page, at the caret', async () => {
		const { field, session } = open([run('If ')]);
		getSelection()!.collapse(field.firstElementChild!, 1);
		expect(paste(field, '<math><msup><mi>x</mi><mn>2</mn></msup></math>', 'x2')).toBe(true);
		await vi.waitFor(() => expect(field.querySelector('[contenteditable="false"]')).not.toBeNull());
		session.read(field);
		expect(shown(session.segments)).toBe('If <x^{2}>');
	});

	it('comes with its text into the same paragraph, also when the field is filled again', async () => {
		const { field, session, pieces } = open([run('abc')]);
		caret(field, 0, 1);
		paste(field, '<p>where <mml:math><mml:mi>x</mml:mi></mml:math></p>', 'where x');
		session.sync(slide('s1', [run('abcd')]));
		session.fill(field);
		await vi.waitFor(() => expect(pieces()).toHaveLength(1));
		expect(shown(session.segments)).toMatch(/^abcd?where <x>d?$/u);
	});

	it('is copied within the notes as it is, without a paragraph of its own', () => {
		const { field, session, pieces } = open([run('If '), equation('x'), run(' b')]);
		caret(field, 0, 3);
		const html = `<html><body><!--StartFragment-->${pieces()[0]!.outerHTML}<!--EndFragment--></body></html>`;
		expect(paste(field, html, 'x')).toBe(true);
		expect(shown(session.segments)).toBe('If <x> b<x>');
		expect(session.segments.at(-1)).toHaveProperty('equationSourceXml', { source: 'x' });
	});
});

describe('replaceEquation', () => {
	it('changes the first equation and nothing beside it', () => {
		expect(
			shown(replaceEquation([run('a '), equation('x'), equation('x')], convertLatexToOmml('y'))),
		).toBe('a <y><x>');
	});

	it('leaves an equation that was not changed as it is, whatever the dialog cannot show', () => {
		const bold = { 'm:sty': { '@_m:val': 'b' } };
		const root = {
			'm:radPr': { 'm:degHide': { '@_m:val': '1' } },
			'm:deg': {},
			'm:e': { 'm:r': { 'm:rPr': bold, 'm:t': 'x' } },
		};
		const segments = [
			run('a '),
			{ ...equation('x'), equationXml: { 'm:oMath': { 'm:rad': root } } },
		];
		const again = convertLatexToOmml(convertOmmlToLatex(segments[1]!.equationXml!));
		expect(replaceEquation(segments, again)[1]).toBe(segments[1]);
		expect(
			replaceEquation(segments, convertLatexToOmml(String.raw`\sqrt{y}`))[1],
		).not.toHaveProperty('equationSourceXml');
	});

	it('gives the new one the size and colour of the former one', () => {
		const look = { '@_sz': '4000', 'a:solidFill': { 'a:srgbClr': { '@_val': 'FFFFFF' } } };
		const white = {
			...equation('x'),
			equationXml: { 'm:oMath': { 'm:r': { 'a:rPr': look, 'm:t': 'x' } } },
		};
		const [changed] = replaceEquation([white], convertLatexToOmml(String.raw`\frac{a}{b}`));
		expect(getOmmlMathColor(changed!.equationXml)).toBe('#FFFFFF');
		expect(getOmmlMathFontSize(changed!.equationXml)).toBe(40);
	});
});

describe('notesEquationHintKey', () => {
	it('explains what the field shows of an equation', () => {
		const notes = [run('a'), equation('x')];
		expect(notesEquationHintKey([run('[Equation]')], false)).toBeUndefined();
		expect(notesEquationHintKey(notes, true)).toBe('pptx.notes.equationEditHint');
		expect(notesEquationHintKey(notes, false)).toBe('pptx.notes.equationKeptHint');
		expect(notesEquationHintKey(notes, false, false)).toBe('pptx.notes.equationHint');
		expect(notesEquationHintKey(notes, true, false)).toBeUndefined();
		// Without the dialog it is as if they could not be changed.
		expect(notesEquationHintKey(notes, true, true, false)).toBeUndefined();
		expect(notesEquationHintKey(notes, false, true, false)).toBe('pptx.notes.equationHint');
	});
});
