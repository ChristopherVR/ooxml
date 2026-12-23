import { expect, it } from 'vitest';
import { VbaHostObjects } from './host-objects';
import { wordVbaHost } from './office-word';
import { VbaRunner } from './runner';
import { channel } from './test-channel';
import type { WordFormField } from './word-story';

const MARK = '\uFFFC';

/** Two text fields, a check box and a drop-down; `echo` copies the first field into the second. */
async function run(body: string, options: { fields?: boolean; echo?: boolean } = {}) {
	const text = { Client: 'Ada', City: 'Rome' };
	let checked = false;
	let selected = 0;
	const entries = ['Red', 'Green'];
	const story = () => {
		const fields: WordFormField[] = [];
		let all = 'Form: ';
		const add = (field: Omit<WordFormField, 'start' | 'end' | 'enabled'>, shown: string) => {
			const start = all.length;
			all += MARK + shown + MARK;
			fields.push({ ...field, enabled: true, start, end: all.length });
			all += ' ';
		};
		add({ kind: 'text', name: 'Client', result: text.Client }, text.Client);
		add({ kind: 'text', name: 'City', result: text.City }, text.City);
		add({ kind: 'checkbox', name: 'Agree', checked, result: checked ? '1' : '0' }, '');
		add({ kind: 'dropDown', name: 'Colour', entries, selected, result: entries[selected]! }, '');
		return { text: all + 'done\r', fields };
	};
	const lines: string[] = [];
	const objects = new VbaHostObjects();
	const bindings = wordVbaHost({
		name: () => 'Form.docm',
		text: () => story().text,
		...(options.fields !== false && {
			formFields: () => story().fields,
			setFormField: ({ name }, change) => {
				if ('checked' in change) checked = change.checked;
				else if ('selected' in change) selected = change.selected;
				else {
					text[name as keyof typeof text] = change.result;
					if (options.echo) text.City = change.result;
				}
			},
		}),
	})(objects);
	const runner = new VbaRunner({
		objects,
		start: channel,
		debug: (line) => lines.push(line.trim()),
	});
	try {
		const loaded = await runner.load({
			...bindings,
			modules: [{ kind: 'standard', name: 'Form', source: `Sub Main()\n${body}\nEnd Sub` }],
		});
		expect(loaded.diagnostics).toEqual([]);
		return { result: await runner.run('Form.Main'), lines, text: story().text };
	} finally {
		runner.dispose();
	}
}

it('lists form fields and reads each kind by name, by index and in a loop', async () => {
	const { result, lines } = await run(`Dim f
Debug.Print ActiveDocument.FormFields.Count
Debug.Print ActiveDocument.FormFields("client").Result
Debug.Print ActiveDocument.FormFields(2).Name & ActiveDocument.FormFields(2).Type
Debug.Print ActiveDocument.FormFields("Agree").CheckBox.Value
Debug.Print ActiveDocument.FormFields("Colour").DropDown.Value & ActiveDocument.FormFields("Colour").Result
Debug.Print ActiveDocument.FormFields("Colour").DropDown.ListEntries(2).Name
Debug.Print ActiveDocument.FormFields("Colour").DropDown.ListEntries.Count
Debug.Print ActiveDocument.FormFields("Colour").CheckBox.Valid
Debug.Print ActiveDocument.FormFields("Agree").Type = wdFieldFormCheckBox
For Each f In ActiveDocument.FormFields
Debug.Print f.Name & f.Enabled
Next f`);
	expect(result).toMatchObject({ ok: true });
	expect(lines).toEqual([
		'4',
		'Ada',
		'City70',
		'False',
		'1Red',
		'Green',
		'2',
		'False',
		'True',
		...['ClientTrue', 'CityTrue', 'AgreeTrue', 'ColourTrue'],
	]);
});

it('sets each kind and keeps later fields and ranges in place', async () => {
	const { result, lines, text } = await run(`Dim c, r
Set c = ActiveDocument.FormFields("City")
Set r = c.Range
ActiveDocument.FormFields("Client").Result = "Grace Hopper"
c.Result = 12
ActiveDocument.FormFields("Agree").CheckBox.Value = True
ActiveDocument.FormFields("Colour").DropDown.Value = 2
Debug.Print Len(r.Text)
Debug.Print ActiveDocument.FormFields("Agree").Result & ActiveDocument.FormFields("Colour").Result
ActiveDocument.FormFields("Colour").Result = "Red"
Debug.Print ActiveDocument.FormFields("Colour").DropDown.Value`);
	expect(result).toMatchObject({ ok: true });
	expect(lines).toEqual(['4', '1Green', '1']);
	expect(text).toContain(`${MARK}Grace Hopper${MARK} ${MARK}12${MARK}`);
});

it('refuses ranges that a calculation elsewhere may have moved', async () => {
	const { result } = await run(
		`Dim c
Set c = ActiveDocument.FormFields("City")
ActiveDocument.FormFields("Client").Result = "Long"
Debug.Print c.Result`,
		{ echo: true },
	);
	expect(result).toMatchObject({ ok: false, error: { number: 5825 } });
});

it.each([
	['a missing name', 'ActiveDocument.FormFields("Nobody").Result = "x"', 5941],
	['an index past the end', 'Debug.Print ActiveDocument.FormFields(5).Name', 5941],
	['an entry that is not listed', 'ActiveDocument.FormFields("Colour").Result = "Blue"', 5941],
	['an entry past the end', 'ActiveDocument.FormFields("Colour").DropDown.Value = 3', 5941],
	['a result for a check box', 'ActiveDocument.FormFields("Agree").Result = "1"', 4605],
	['the box of a text field', 'Debug.Print ActiveDocument.FormFields("City").CheckBox.Value', 4605],
])('refuses %s', async (_name, body, number) => {
	expect((await run(body)).result).toMatchObject({ ok: false, error: { number } });
});

it('has no FormFields where the host offers none', async () => {
	expect(
		(await run('Debug.Print ActiveDocument.FormFields.Count', { fields: false })).result,
	).toMatchObject({ ok: false, error: { number: 438 } });
});
