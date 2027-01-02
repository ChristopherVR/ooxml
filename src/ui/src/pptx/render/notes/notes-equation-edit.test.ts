// @vitest-environment happy-dom
import { convertLatexToOmml, convertOmmlToLatex } from 'ooxml-core/math';
import type { PptxSlide, TextSegment } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { notesEquationHintKey } from './notes-editor';
import { NotesEquationDialog, replaceEquation } from './notes-equation-edit';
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
	const ask = vi.fn();
	dialog.attach(root, ask);
	const pieces = () => field.querySelectorAll<HTMLElement>('[contenteditable="false"]');
	return { field, edits, session, dialog, ask, pieces };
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
		expect(shown(edits[0]!.segments)?.trim()).toBe('<a+b>If <x>');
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
		const event = new Event('paste', { bubbles: true, cancelable: true });
		const data: Record<string, string> = {
			'text/html': '<math><msup><mi>x</mi><mn>2</mn></msup></math>',
			'text/plain': 'x2',
		};
		Object.defineProperty(event, 'clipboardData', {
			value: { getData: (type: string) => data[type] ?? '' },
		});
		field.dispatchEvent(event);
		expect(event.defaultPrevented).toBe(true);
		await vi.waitFor(() => expect(field.querySelector('[contenteditable="false"]')).not.toBeNull());
		session.read(field);
		expect(shown(session.take()?.segments)).toBe('If <x^{2}>');
	});
});

describe('replaceEquation', () => {
	it('changes the first equation and nothing beside it', () => {
		expect(
			shown(replaceEquation([run('a '), equation('x'), equation('x')], convertLatexToOmml('y'))),
		).toBe('a <y><x>');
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
	});
});
