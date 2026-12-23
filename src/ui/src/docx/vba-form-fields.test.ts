// @vitest-environment jsdom
import {
	createDocument,
	type DocumentProtection,
	type FormField,
	type TextRun,
} from 'ooxml-core/docx';
import { fieldGuardPlugin, formFieldGuardPlugin, formTextResults } from 'ooxml-core/docx/ui';
import { VbaHostObjects, VbaRunner } from 'ooxml-core/vba/run';
import { history, redo, undo } from 'prosemirror-history';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { expect, it, onTestFinished } from 'vitest';
import { testVbaWorker } from '../vba/__fixtures__/worker';
import type { EditorCore } from './editor-core';
import { formFieldMacrosPlugin } from './form-field-macros';
import { docToModel, modelToDoc } from './model-adapter';
import { documentVbaHost } from './vba-host';

const FORMS: DocumentProtection = { edit: 'forms', enforced: true };
const BLANK = '\u2002'.repeat(5);

const textField = (name: string, value: TextRun[], more: Partial<FormField> = {}): TextRun[] => [
	{
		text: '',
		bold: true,
		fieldChar: 'begin',
		formField: { kind: 'text', name, textInput: {}, ...more },
	},
	{ text: '', fieldCode: ' FORMTEXT ' },
	{ text: '', fieldChar: 'separate' },
	...value.map((run) => ({ ...run, field: { instr: 'FORMTEXT' } })),
	{ text: '', fieldChar: 'end' },
];
const control = (formField: FormField, code: string): TextRun[] => [
	{ text: '', fieldChar: 'begin', formField },
	{ text: '', fieldCode: code },
	{ text: '', fieldChar: 'end' },
];

function setup(
	options: { protection?: DocumentProtection; tracked?: boolean; shared?: boolean } = {},
) {
	const model = createDocument();
	model.blocks = [
		{
			type: 'paragraph',
			id: 'p1',
			runs: [
				{ text: 'Name: ' },
				...textField('Client', [{ text: 'Ada', bold: true }], { exitMacro: 'Main' }),
				{ text: ' code ' },
				...textField('Code', [{ text: BLANK }], { textInput: { maxLength: 4 } }),
				...textField('Total', [{ text: '1' }], { enabled: false }),
				...textField('Mixed', [{ text: 'a', bold: true }, { text: 'b' }]),
				...textField('Empty', []),
				...control(
					{ kind: 'checkbox', name: 'Agree', enabled: false, checkBox: { default: false } },
					' FORMCHECKBOX ',
				),
				...control(
					{ kind: 'dropDown', name: 'Colour', dropDown: { entries: ['Red', 'Green'] } },
					' FORMDROPDOWN ',
				),
			],
		},
	];
	if (options.protection) model.protection = options.protection;
	const exits: string[][] = [];
	const doc = modelToDoc(model);
	const view = new EditorView(document.body, {
		state: EditorState.create({
			doc,
			plugins: [
				history(),
				fieldGuardPlugin(),
				formFieldGuardPlugin(() => options.protection),
				formFieldMacrosPlugin(
					() => options.protection,
					(names) => exits.push([...names]),
				),
			],
		}),
		handleScrollToSelection: () => true,
	});
	onTestFinished(() => {
		view.destroy();
		document.body.replaceChildren();
	});
	const core = {
		view,
		model,
		shell: {},
		canEditBody: () => true,
		targetView: () => view,
		collab: { active: options.shared === true },
		recordsChanges: () => options.tracked === true,
		loadGeneration: 1,
	} as unknown as EditorCore;
	const run = async (body: string) => {
		const objects = new VbaHostObjects();
		const host = documentVbaHost(core)(objects);
		const lines: string[] = [];
		const runner = new VbaRunner({
			objects,
			debug: (line) => lines.push(line.trimEnd()),
			start: testVbaWorker,
		});
		try {
			const module = {
				kind: 'standard' as const,
				name: 'Test',
				source: `Sub Main()\n${body}\nEnd Sub`,
			};
			expect((await runner.load({ ...host, modules: [module] })).diagnostics).toEqual([]);
			return { result: await runner.run('Test.Main'), lines };
		} finally {
			runner.dispose();
		}
	};
	const value = (name: string) => {
		const found = formTextResults(view.state.doc).find(({ field }) => field.name === name)!;
		return view.state.doc.textBetween(found.from, found.to);
	};
	const field = (name: string) =>
		docToModel(view.state.doc, model, doc)
			.blocks.flatMap((block) => (block.type === 'paragraph' ? block.runs : []))
			.find((run) => run.formField?.name === name)!.formField!;
	return { view, doc, run, value, field, exits };
}

it('reads the fields of the body in order, a blank and an empty one included', async () => {
	const { run } = setup();
	const { result, lines } = await run(`Dim f
For Each f In ActiveDocument.FormFields
Debug.Print f.Name & "|" & f.Type & "|" & f.Enabled & "|" & Len(f.Result)
Next f
Debug.Print ActiveDocument.FormFields("Client").Result & ActiveDocument.FormFields("Colour").Result`);
	expect(result).toMatchObject({ ok: true });
	expect(lines).toEqual([
		'Client|70|True|3',
		'Code|70|True|5',
		'Total|70|False|1',
		'Mixed|70|True|2',
		'Empty|70|True|0',
		'Agree|71|False|1',
		'Colour|83|True|3',
		'AdaRed',
	]);
});

it.each([undefined, FORMS])(
	'fills every kind of field, one undo step each (%o)',
	async (protection) => {
		const { view, doc, run, value, field, exits } = setup({ ...(protection && { protection }) });
		const { result } = await run(`ActiveDocument.FormFields("Client").Result = "Grace"
ActiveDocument.FormFields("Code").Result = "A12"
ActiveDocument.FormFields("Total").Result = 42
ActiveDocument.FormFields("Empty").Result = "new"
ActiveDocument.FormFields("Agree").CheckBox.Value = True
ActiveDocument.FormFields("Colour").DropDown.Value = 2`);
		expect(result).toMatchObject({ ok: true });
		expect(['Client', 'Code', 'Total', 'Empty'].map(value)).toEqual(['Grace', 'A12', '42', 'new']);
		expect(field('Agree').checkBox?.checked).toBe(true);
		expect(field('Colour').dropDown?.result).toBe(1);
		expect(exits).toEqual([]);
		// The value keeps its formatting; an empty one takes the field's.
		for (const text of ['Grace', 'new']) {
			let bold = false;
			view.state.doc.descendants((node) => {
				if (node.text === text) bold = node.marks.some((mark) => mark.type.name === 'bold');
			});
			expect(bold).toBe(true);
		}
		const filled = view.state.doc;
		for (let step = 0; step < 6; step++) expect(undo(view.state, view.dispatch)).toBe(true);
		expect(view.state.doc.eq(doc)).toBe(true);
		for (let step = 0; step < 6; step++) redo(view.state, view.dispatch);
		expect(view.state.doc.eq(filled)).toBe(true);
	},
);

it('leaves the blank Word writes when the text is empty', async () => {
	const { run, value } = setup({ protection: FORMS });
	expect((await run('ActiveDocument.FormFields("Client").Result = ""')).result.ok).toBe(true);
	expect(value('Client')).toBe(BLANK);
});

it('keeps the rest of a protected form read-only for macros', async () => {
	const { view, doc, run } = setup({ protection: FORMS });
	const { result } = await run('ActiveDocument.Range(0, 4).Text = "Nom"');
	expect(result).toMatchObject({ ok: false, error: { number: 70 } });
	expect(view.state.doc.eq(doc)).toBe(true);
});

it.each([
	['a longer text than allowed', {}, '("Code").Result = "12345"', 4609],
	['a value in several formats', {}, '("Mixed").Result = "x"', 4605],
	['a paragraph break', {}, '("Client").Result = "a" & vbCr & "b"', 4605],
	['tracked changes', { tracked: true }, '("Client").Result = "x"', 70],
	['a shared session', { shared: true }, '("Client").Result = "x"', 70],
	[
		'a read-only protection',
		{ protection: { edit: 'readOnly', enforced: true } as DocumentProtection },
		'("Agree").CheckBox.Value = True',
		70,
	],
])('refuses %s', async (_name, options, body, number) => {
	const { view, doc, run } = setup(options);
	const { result } = await run(`ActiveDocument.FormFields${body}`);
	expect(result).toMatchObject({ ok: false, error: { number } });
	expect(view.state.doc.eq(doc)).toBe(true);
});

it('lets the exit macro of one field fill another', async () => {
	const { view, run, value, exits } = setup({ protection: FORMS });
	const { from } = formTextResults(view.state.doc)[0]!;
	const select = (at: number) =>
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
	select(from + 1);
	select(1);
	expect(exits).toEqual([['Main']]);
	const { result } = await run(`If ActiveDocument.FormFields("Client").Result = "Ada" Then
ActiveDocument.FormFields("Total").Result = "7"
End If`);
	expect(result).toMatchObject({ ok: true });
	expect(value('Total')).toBe('7');
	expect(exits).toHaveLength(1);
});
