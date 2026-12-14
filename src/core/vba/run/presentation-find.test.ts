import { expect, it } from 'vitest';
import { VbaHostObjects } from './host-objects';
import { powerPointVbaHost } from './office-documents';
import { VbaRunner } from './runner';
import { channel } from './test-channel';

async function run(source: string, writableText = true) {
	const objects = new VbaHostObjects();
	let text = 'cat catalog CAT cat';
	const shape = {
		name: 'Caption',
		get text() {
			return text;
		},
		replaceText: (next: string) => {
			text = next;
		},
	};
	const bindings = powerPointVbaHost({
		name: () => 'Talk.pptm',
		pages: () => [{ name: 'Slide1', shapes: [shape] }],
		writableText,
	})(objects);
	const lines: string[] = [];
	const runner = new VbaRunner({ objects, start: channel, debug: (t) => lines.push(t.trim()) });
	try {
		const loaded = await runner.load({
			...bindings,
			modules: [
				{
					kind: 'standard',
					name: 'M',
					source: `Sub Main()
Dim r As TextRange, hit As TextRange
Set r = ActivePresentation.Slides(1).Shapes(1).TextFrame.TextRange
${source}
End Sub`,
				},
			],
		});
		expect(loaded.diagnostics).toEqual([]);
		const result = await runner.run('M.Main');
		return { lines, text, result };
	} finally {
		runner.dispose();
	}
}

it('applies After relative to the TextRange and returns a live range with absolute positions', async () => {
	const output = await run(
		`Set hit = r.Find("cat", After:=1, WholeWords:=msoTrue)
Debug.Print hit.Start
Debug.Print hit.Text
Set hit = r.Characters(4, 15).Find("CAT", 4, msoTrue, msoTrue)
Debug.Print hit.Start
Set hit = r.Find("cat", 19)
Debug.Print hit Is Nothing`,
		false,
	);
	expect(output).toMatchObject({ result: { ok: true }, lines: ['13', 'CAT', '13', 'True'] });
});

it('replaces the first eligible occurrence and returns the new text range', async () => {
	const output = await run(`Set hit = r.Replace("cat", "doggie", 4, msoFalse, msoTrue)
Debug.Print hit.Start
Debug.Print hit.Length
Debug.Print hit.Text
Debug.Print r.Text`);
	expect(output).toMatchObject({
		result: { ok: true },
		text: 'cat catalog doggie cat',
		lines: ['13', '6', 'doggie', 'cat catalog doggie cat'],
	});
});

it('keeps replacements off read-only presentations', async () => {
	const output = await run('Set hit = r.Replace("cat","fox")', false);
	expect(output).toMatchObject({ result: { ok: false }, text: 'cat catalog CAT cat' });
});
