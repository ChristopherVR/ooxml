// @vitest-environment jsdom
import {
	createDocument,
	type DocumentProtection,
	type FormField,
	type TextRun,
} from 'ooxml-core/docx';
import { formFieldOfNode, formTextResults } from 'ooxml-core/docx/ui';
import { history, redo, undo } from 'prosemirror-history';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { MACRO_EDIT_META, formFieldMacrosPlugin } from './form-field-macros';
import { modelToDoc } from './model-adapter';

afterEach(() => (document.body.innerHTML = ''));

const FORMS: DocumentProtection = { edit: 'forms', enforced: true };
const text = (name: string, macros: Partial<FormField>): TextRun[] => [
	{ text: '', fieldChar: 'begin', formField: { kind: 'text', name, textInput: {}, ...macros } },
	{ text: '', fieldCode: ' FORMTEXT ' },
	{ text: '', fieldChar: 'separate' },
	{ text: name, field: { instr: 'FORMTEXT' } },
	{ text: '', fieldChar: 'end' },
];
const box: TextRun[] = [
	{
		text: '',
		fieldChar: 'begin',
		formField: { kind: 'checkbox', checkBox: { default: false }, entryMacro: 'EnterBox' },
	},
	{ text: '', fieldCode: ' FORMCHECKBOX ' },
	{ text: '', fieldChar: 'end' },
];

function mount(protection: DocumentProtection | undefined = FORMS) {
	const model = createDocument();
	model.blocks = [
		{
			type: 'paragraph',
			id: 'p1',
			runs: [
				{ text: 'Start ' },
				...text('First', { entryMacro: 'EnterFirst', exitMacro: 'LeaveFirst' }),
				{ text: ' and ' },
				...text('Second', { entryMacro: 'Module1.EnterSecond' }),
				{ text: ' then ' },
				...box,
				{ text: ' end of the form' },
			],
		},
	];
	const runs: string[][] = [];
	const host = document.createElement('div');
	document.body.append(host);
	const view = new EditorView(host, {
		state: EditorState.create({
			doc: modelToDoc(model),
			plugins: [
				history(),
				formFieldMacrosPlugin(
					() => protection,
					(names) => runs.push([...names]),
				),
			],
		}),
	});
	const to = (position: number, meta?: string) => {
		const tr = view.state.tr.setSelection(TextSelection.create(view.state.doc, position));
		view.dispatch(meta ? tr.setMeta(meta, true) : tr);
	};
	const result = (name: string) =>
		formTextResults(view.state.doc).find((item) => item.field.name === name)!;
	const checkBox = () => {
		let found = -1;
		view.state.doc.descendants((node, pos) => {
			if (formFieldOfNode(node)?.kind === 'checkbox') found = pos;
		});
		return found;
	};
	return { view, runs, to, result, checkBox };
}

describe('entry and exit macros of form fields', () => {
	it('names the exit macro of the field left, then the entry macro of the next', () => {
		const { view, runs, to, result, checkBox } = mount();
		to(result('First').from + 1);
		to(result('First').from + 2);
		view.dispatch(view.state.tr.insertText('x', result('First').from + 1));
		expect(runs).toEqual([['EnterFirst']]);
		to(result('Second').from + 1);
		to(checkBox());
		to(2);
		expect(runs.slice(1)).toEqual([['LeaveFirst', 'Module1.EnterSecond'], ['EnterBox']]);
		view.destroy();
	});

	it('is not raised by an undo or a redo', () => {
		const { view, runs, to, result } = mount();
		to(result('First').from + 1);
		view.dispatch(view.state.tr.insertText('x', result('First').from + 1));
		to(2);
		const before = runs.length;
		undo(view.state, view.dispatch);
		redo(view.state, view.dispatch);
		expect(runs).toHaveLength(before);
		view.destroy();
	});

	it('says nothing in a document that is not a protected form', () => {
		for (const protection of [undefined, { ...FORMS, enforced: false }] as const) {
			const { view, runs, to, result } = mount(protection ?? { edit: 'none', enforced: true });
			to(result('First').from + 1);
			to(2);
			expect(runs).toEqual([]);
			view.destroy();
		}
	});

	it('is not raised by a macro’s own selection, nor for a field that was deleted', () => {
		const { view, runs, to, result } = mount();
		to(result('First').from + 1, MACRO_EDIT_META);
		expect(runs).toEqual([]);
		const { begin, to: end } = result('First');
		view.dispatch(view.state.tr.delete(begin, end + 1));
		expect(runs).toEqual([]);
		to(result('Second').from + 1);
		expect(runs).toEqual([['Module1.EnterSecond']]);
		view.destroy();
	});
});
