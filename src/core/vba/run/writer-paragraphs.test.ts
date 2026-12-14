import { afterEach, describe, expect, it } from 'vitest';
import { basicVbaModule, VbaHostObjects, VbaRunner, writerVbaHost } from './index';
import { channel } from './test-channel';

const runs: VbaRunner[] = [];
afterEach(() => {
	for (const r of runs.splice(0)) r.dispose();
});
async function load(source: string, initial = 'Alpha\rBeta\rGamma\r', editable = true) {
	let text = initial;
	const objects = new VbaHostObjects();
	const host = writerVbaHost({
		name: () => 'Story.odt',
		text: () => text,
		...(editable
			? {
					replaceText: ({ start, end }: { start: number; end: number }, value: string) => {
						text = text.slice(0, start) + value + text.slice(end);
						return start + value.length;
					},
				}
			: {}),
	})(objects);
	const runner = new VbaRunner({ objects, start: channel });
	runs.push(runner);
	const module = basicVbaModule('Tools', 'Option VBASupport 1\nOption Explicit\n' + source);
	expect((await runner.load({ ...host, modules: [module] })).diagnostics).toEqual([]);
	return {
		runner,
		text: () => text,
		external: () => {
			text = 'Other\r';
		},
	};
}

describe('Writer main story paragraphs', () => {
	it('matches native paragraph navigation and preserves the caret on failed travel', async () => {
		const h = await load(`Function Report() As String
Dim c As Object
Set c = ThisComponent.Text.createTextCursor()
If Not c.gotoStartOfParagraph(False) Then Exit Function
If Not c.gotoNextParagraph(False) Then Exit Function
If Not c.isStartOfParagraph() Then Exit Function
If Not c.gotoEndOfParagraph(True) Then Exit Function
If Not c.isEndOfParagraph() Then Exit Function
Report = c.String
c.gotoNextParagraph False
c.gotoEndOfParagraph False
If c.gotoNextParagraph(False) Then Exit Function
c.gotoPreviousParagraph False
c.gotoPreviousParagraph False
If c.gotoPreviousParagraph(False) Then Exit Function
c.gotoEndOfParagraph True
Report = Report & ":" & c.String
End Function`);
		expect(await h.runner.run('Report')).toMatchObject({
			ok: true,
			value: { t: 'string', v: 'Beta:Alpha' },
		});
	});

	it('enumerates empty paragraphs and tracks the next paragraph through length-changing edits', async () => {
		const h = await load(
			`Function Report() As String
Dim e As Object, p As Object
Set e = ThisComponent.Text.createEnumeration()
Do While e.hasMoreElements()
Set p = e.nextElement()
If p.supportsService("com.sun.star.text.Paragraph") Then
Report = Report & "[" & p.String & "]"
If p.String = "A" Then p.String = "Longer"
End If
Loop
End Function`,
			'A\r\rLast\r',
		);
		expect(await h.runner.run('Report')).toMatchObject({
			ok: true,
			value: { t: 'string', v: '[A][][Last]' },
		});
		expect(h.text()).toBe('Longer\r\rLast\r');
	});

	it('refuses exhausted and stale enumerations, table rows and protected edits', async () => {
		const h = await load(
			`Dim e As Object
Sub Keep()
Set e = ThisComponent.Text.createEnumeration()
End Sub
Sub Consume()
Debug.Print e.nextElement().String
End Sub
Sub Edit()
ThisComponent.Text.createEnumeration().nextElement().String = "New"
End Sub`,
			'Only\r',
			false,
		);
		expect(await h.runner.run('Edit')).toMatchObject({ error: { number: 70 } });
		expect(h.text()).toBe('Only\r');
		expect((await h.runner.run('Keep')).ok).toBe(true);
		expect((await h.runner.run('Consume')).ok).toBe(true);
		expect(await h.runner.run('Consume')).toMatchObject({ error: { number: 9 } });
		expect((await h.runner.run('Keep')).ok).toBe(true);
		h.external();
		expect(await h.runner.run('Consume')).toMatchObject({ error: { number: 5825 } });
		const table = await load(
			'Sub ReadTable()\nDebug.Print ThisComponent.Text.createEnumeration().nextElement().String\nEnd Sub',
			'A\r\u0007\r',
		);
		expect(await table.runner.run('ReadTable')).toMatchObject({ error: { number: 438 } });
	});
});
