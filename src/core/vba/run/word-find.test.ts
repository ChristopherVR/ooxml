import { expect, it } from 'vitest';
import { VbaHostObjects } from './host-objects';
import { wordVbaHost } from './office-word';
import { VbaRunner } from './runner';
import { channel } from './test-channel';

async function run(body: string, initial = 'cat catalog CAT dog\r', editable = true) {
	let text = initial;
	let selection = { start: 0, end: 0 };
	const lines: string[] = [];
	const objects = new VbaHostObjects();
	const bindings = wordVbaHost({
		name: () => 'Story.docm',
		text: () => text,
		selection: () => selection,
		select: (next) => {
			selection = next;
		},
		...(editable
			? {
					replaceText: ({ start, end }, value) => {
						text = text.slice(0, start) + value + text.slice(end);
						return start + value.length;
					},
				}
			: {}),
	})(objects);
	const runner = new VbaRunner({
		objects,
		start: channel,
		debug: (line) => lines.push(line.trim()),
	});
	try {
		const loaded = await runner.load({
			...bindings,
			modules: [{ kind: 'standard', name: 'Story', source: 'Sub Main()\n' + body + '\nEnd Sub' }],
		});
		expect(loaded.diagnostics).toEqual([]);
		const result = await runner.run('Story.Main');
		return { result, text, selection, lines };
	} finally {
		runner.dispose();
	}
}

it('finds backwards and redefines only the supplied Word range', async () => {
	const output = await run(`Dim r As Range
Set r = ActiveDocument.Content
With r.Find
    .ClearFormatting
    .Text = "cat"
    .MatchWholeWord = True
    .Forward = False
    Debug.Print .Execute
    Debug.Print .Found
End With
Debug.Print r.Text
Debug.Print r.Start`);
	expect(output).toMatchObject({
		result: { ok: true },
		selection: { start: 0, end: 0 },
		lines: ['True', 'True', 'CAT', '12'],
	});
});

it('edits only matching words and moves a second live range', async () => {
	const output = await run(`Dim tail As Range
Set tail = ActiveDocument.Range(16, 19)
With ActiveDocument.Content.Find
    .Replacement.ClearFormatting
    .Replacement.Text = "kitten"
    .Execute FindText:="cat", MatchWholeWord:=True, Wrap:=wdFindStop, Replace:=wdReplaceAll
End With
Debug.Print tail.Start
Debug.Print tail.Text`);
	expect(output).toMatchObject({
		result: { ok: true },
		text: 'kitten catalog KITTEN dog\r',
		lines: ['22', 'dog'],
	});
});

it('supports literal punctuation, tabs and replacement on Selection.Find', async () => {
	const output = await run(
		`With Selection.Find
    Debug.Print .Execute(FindText:="a.b^t", MatchCase:=True)
    Debug.Print Selection.Text
    .Execute FindText:="xyz", ReplaceWith:="ok", Replace:=wdReplaceOne
End With`,
		'aXb\ta.b\txyz\r',
	);
	expect(output).toMatchObject({
		result: { ok: true },
		text: 'aXb\ta.b\tok\r',
		selection: { start: 8, end: 10 },
		lines: ['True', 'a.b'],
	});
});

it.each([
	['MatchWildcards:=True', 445, true],
	['Replace:=wdReplaceOne', 70, false],
	['Format:=True', 445, true],
	['Wrap:=wdFindAsk', 445, true],
] as const)('rejects %s without an edit', async (args, number, editable) => {
	const output = await run(
		'ActiveDocument.Content.Find.Execute FindText:="cat", ' + args,
		'cat\r',
		editable,
	);
	expect(output).toMatchObject({ result: { ok: false, error: { number } }, text: 'cat\r' });
});

it('bounds replace-all before applying any changes', async () => {
	const original = 'cat '.repeat(257) + '\r';
	const output = await run(
		'ActiveDocument.Content.Find.Execute FindText:="cat", Replace:=wdReplaceAll',
		original,
	);
	expect(output).toMatchObject({ result: { ok: false, error: { number: 7 } }, text: original });
});
