import { expect, it } from 'vitest';
import { VbaHostObjects } from './host-objects';
import { wordVbaHost } from './office-word';
import { writerVbaHost } from './writer-host';
import { detectedBasicModule } from './basic-module';
import { VbaRunner } from './runner';
import { channel } from './test-channel';

async function run(body: string, writer = false, writable = true) {
	const left = { bold: true, italic: false, family: 'Georgia', size: 14 };
	const right = { bold: false, italic: true, family: 'Calibri', size: 12 };
	const runs = [{ ...left }, { ...left }, { ...right }, { ...right }];
	let revision = {};
	const objects = new VbaHostObjects();
	const host = writer ? writerVbaHost : wordVbaHost;
	const bindings = host({
		name: () => 'Font',
		text: () => 'abcd\r',
		selection: () => ({ start: 0, end: 4 }),
		revision: () => revision,
		font({ start, end }) {
			const selected = runs.slice(start, Math.max(start + 1, end));
			const first = selected[0]!;
			const same = <K extends keyof typeof first>(key: K) =>
				selected.every((piece) => piece[key] === first[key]) ? first[key] : null;
			return {
				bold: same('bold'),
				italic: same('italic'),
				family: same('family'),
				size: same('size'),
			};
		},
		...(writable && {
			formatFont({ start, end }, patch) {
				for (const piece of runs.slice(start, end)) Object.assign(piece, patch);
				revision = {};
			},
		}),
	})(objects);
	const lines: string[] = [];
	const runner = new VbaRunner({
		objects,
		start: channel,
		debug: (line) => lines.push(line.trim()),
	});
	try {
		const source = 'Sub Main()\n' + body + '\nEnd Sub';
		const module = writer
			? detectedBasicModule('Test', source)
			: { kind: 'standard' as const, name: 'Test', source };
		expect((await runner.load({ ...bindings, modules: [module] })).diagnostics).toEqual([]);
		return { result: await runner.run('Test.Main'), lines, runs };
	} finally {
		runner.dispose();
	}
}

it('reads native mixed sentinels and toggles from the first character across a live Word range', async () => {
	const output = await run(`Dim f As Font, r As Range
Set r = ActiveDocument.Range(0, 4)
Set f = r.Font
Debug.Print f.Bold = wdUndefined
Debug.Print f.Italic
Debug.Print f.Name = ""
Debug.Print f.Size = wdUndefined
f.Bold = wdToggle
Selection.Font.Italic = wdToggle
Debug.Print r.Font.Bold
Debug.Print r.Font.Italic
f.Name = "Tahoma"
f.Size = 13.86
Debug.Print f.Size
Debug.Print Selection.Font.Name
Debug.Print r.Text`);
	expect(output).toMatchObject({
		result: { ok: true },
		lines: ['True', '9999999', 'True', 'True', '0', '-1', '13.5', 'Tahoma', 'abcd'],
	});
	for (const run of output.runs)
		expect(run).toEqual({ bold: false, italic: true, size: 13.5, family: 'Tahoma' });
});

it('reports void mixed properties and applies only exposed Writer attributes', async () => {
	const output = await run(
		`Dim c As Object
c = ThisComponent.Text.createTextCursor()
c.gotoEnd(True)
Debug.Print IsEmpty(c.CharWeight)
Debug.Print IsEmpty(c.CharPosture)
Debug.Print IsEmpty(c.CharHeight)
Debug.Print IsEmpty(c.CharFontName)
c.CharWeight = com.sun.star.awt.FontWeight.BOLD
c.CharPosture = com.sun.star.awt.FontSlant.NONE
c.CharHeight = 16.5
c.CharFontName = "Georgia"
Debug.Print c.CharWeight
Debug.Print c.CharPosture
Debug.Print c.CharHeight
Debug.Print c.CharFontName`,
		true,
	);
	expect(output).toMatchObject({
		result: { ok: true },
		lines: ['True', 'True', 'True', 'True', '150', '0', '16.5', 'Georgia'],
	});
});

it.each([
	['ActiveDocument.Content.Font.Size = 0', false, 5843],
	['Selection.Font.Size = 1638.5', false, 5843],
	['Selection.Font.Name = ""', false, 5],
	['Selection.Font.Bold = "bad"', false, 13],
	['ThisComponent.Text.createTextCursor().CharWeight = 110', true, 5],
	['ThisComponent.Text.createTextCursor().CharPosture = 1', true, 5],
	['ThisComponent.Text.createTextCursor().CharHeight = 14.25', true, 5],
] as const)('refuses unsupported value in %s', async (body, writer, number) => {
	expect((await run(body, writer)).result).toMatchObject({ ok: false, error: { number } });
});

it('requires a writable formatting port', async () => {
	expect((await run('Selection.Font.Bold = True', false, false)).result).toMatchObject({
		ok: false,
		error: { number: 70 },
	});
});

it('applies character properties across the whole word strictly inside a collapsed Writer cursor', async () => {
	const output = await run(
		`Dim c As Object
c = ThisComponent.Text.createTextCursor()
If Not c.goRight(2,False) Then Exit Sub
c.CharWeight=150
c.CharHeight=17
Debug.Print c.isCollapsed()
Debug.Print c.CharWeight`,
		true,
	);
	expect(output).toMatchObject({ result: { ok: true }, lines: ['True', '150'] });
	expect(output.runs.every((run) => run.bold && run.size === 17)).toBe(true);
});

it('requires an insertion capability to accept Writer properties at a word boundary', async () => {
	const output = await run('ThisComponent.Text.createTextCursor().CharWeight = 150', true);
	expect(output.result).toMatchObject({ ok: false, error: { number: 438 } });
	expect(output.runs.map((r) => r.bold)).toEqual([true, true, false, false]);
});
