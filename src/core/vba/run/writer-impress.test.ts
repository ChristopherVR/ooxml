import { afterEach, describe, expect, it } from 'vitest';
import { basicVbaModule } from './basic-module';
import { VbaHostError, VbaHostObjects } from './host-objects';
import { impressVbaHost } from './impress-host';
import type { VbaOfficeHost } from './office';
import type { VbaOfficeShape } from './office-documents';
import { VbaRunner } from './runner';
import { channel } from './test-channel';
import { writerVbaHost } from './writer-host';

const runners: VbaRunner[] = [];
afterEach(() => {
	for (const runner of runners.splice(0)) runner.dispose();
});
async function load(host: VbaOfficeHost, source: string) {
	const objects = new VbaHostObjects();
	const bindings = host(objects);
	const runner = new VbaRunner({ start: channel, objects });
	runners.push(runner);
	const module = basicVbaModule('Tools', 'Option VBASupport 1\nOption Explicit\n' + source);
	const result = await runner.load({ ...bindings, modules: [module] });
	expect(result.diagnostics).toEqual([]);
	return runner;
}

describe('Writer and Impress macros in VBA compatibility mode', () => {
	it('reproduces the Windows Writer cursor sequence from basic-uno-acceptance.py', async () => {
		let text = 'A Draft\r';
		const runner = await load(
			writerVbaHost({
				name: () => 'Draft.odt',
				text: () => text,
				lineEnding: '\r\n',
				replaceText: ({ start, end }, value) => {
					text = text.slice(0, start) + value + text.slice(end);
					return start + value.length;
				},
			}),
			`Function CheckText() As String
Dim t As Object, c As Object
Set t = ThisComponent.Text
Set c = t.createTextCursor()
c.gotoStart False
c.goRight 2, False
c.goRight 5, True
c.String = "Report"
c.gotoEnd False
t.insertControlCharacter c, 0, False
t.insertString c, "Done", False
CheckText = t.String
End Function`,
		);
		expect(await runner.run('CheckText')).toMatchObject({
			ok: true,
			value: { t: 'string', v: 'A Report\r\nDone' },
		});
	});

	it('matches native Impress page counts and readback on a supplied text shape', async () => {
		let text = '';
		const runner = await load(
			impressVbaHost({
				name: () => 'Deck.odp',
				writableText: true,
				pages: () => [
					{
						name: 'Page 1',
						shapes: [
							{
								name: 'Title',
								get text() {
									return text;
								},
								replaceText: (value) => {
									text = value;
								},
							},
						],
					},
				],
			}),
			`Function CheckShape() As String
Dim pages As Object, page As Object, shape As Object
Set pages = ThisComponent.DrawPages
Set page = pages.getByIndex(0)
Set shape = page.getByIndex(page.getCount() - 1)
shape.String = "Ready"
CheckShape = pages.getCount() & ":" & shape.getString()
End Function`,
		);
		expect(await runner.run('CheckShape')).toMatchObject({
			ok: true,
			value: { t: 'string', v: '1:Ready' },
		});
	});

	it('edits the main Writer story and shares live ranges with Word', async () => {
		let text = 'Notes\rDraft\r';
		let selection = { start: 0, end: 5 };
		const host = writerVbaHost({
			name: () => 'Notes.odt',
			text: () => text,
			selection: () => selection,
			select: (value) => {
				selection = value;
			},
			replaceText: ({ start, end }, value) => {
				text = text.slice(0, start) + value + text.slice(end);
				return start + value.length;
			},
		});
		const run = await load(
			host,
			`Function Edit() As String
Dim t As Object, c As Object, other As Object, tail As Range
Set t = ThisComponent.getText()
Set tail = ActiveDocument.Paragraphs.Last.Range
Set c = t.createTextCursorByRange(ThisComponent.getCurrentSelection().getByIndex(0))
t.insertString c, "Report", True
t.insertString c, "A ", False
If tail.Start <> 9 Then Exit Function
Set other = t.createTextCursorByRange(c.getEnd())
other.gotoEnd True
other.setString "!"
ThisComponent.CurrentController.select c
Edit = c.String & ":" & Selection.Text & ":" & t.getString()
End Function
Function Append() As String
Dim t As Object, c As Object
Set t = ThisComponent.Text
Set c = t.createTextCursor()
c.gotoEnd False
t.insertControlCharacter c, com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK, False
t.insertString c, "Done", False
If Not c.goLeft(4, True) Then Exit Function
Append = c.getString()
c.collapseToEnd
If c.goRight(4, True) Then Append = "unexpected move"
If Not c.isCollapsed() Then Append = "unexpected expansion"
End Function
Function View() As String
Dim c As Object
Set c = ThisComponent.getCurrentController().getViewCursor()
c.gotoStart False
c.goRight 2, True
c.String = "The "
View = Selection.Text & ":" & ThisComponent.Text.String
End Function`,
		);
		expect(await run.run('Edit')).toMatchObject({
			value: { t: 'string', v: 'Report:Report:A Report!' },
		});
		expect(selection).toEqual({ start: 2, end: 8 });
		expect(await run.run('Append')).toMatchObject({ value: { t: 'string', v: 'Done' } });
		expect(text).toBe('A Report!\rDone\r');
		expect(await run.run('View')).toMatchObject({
			value: { t: 'string', v: 'The :The Report!\nDone' },
		});
		expect(text).toBe('The Report!\rDone\r');
	});

	it('checks Writer range ownership, edit access, stale documents and text budgets', async () => {
		let text = 'One\r';
		const run = await load(
			writerVbaHost({ name: () => 'One.odt', text: () => text }),
			`Dim c As Object
Sub Keep()
Set c = ThisComponent.Text.createTextCursor()
End Sub
Sub ReadOnly()
ThisComponent.Text.String = "No"
End Sub
Sub Foreign()
ThisComponent.Text.insertString ActiveDocument.Content, "No", False
End Sub
Sub BadCount()
c.goRight 32768, True
End Sub
Sub Stale()
Debug.Print c.String
End Sub
Sub Oversize()
Debug.Print ThisComponent.Text.getString()
End Sub
Sub Missing()
ThisComponent.store
End Sub`,
		);
		expect(await run.run('Keep')).toMatchObject({ status: 'completed' });
		for (const [macro, number] of [
			['ReadOnly', 70],
			['Foreign', 13],
			['BadCount', 5],
			['Missing', 438],
		] as const)
			expect(await run.run(macro)).toMatchObject({ status: 'runtime', error: { number } });
		expect(text).toBe('One\r');
		text = 'x'.repeat(1_000_001) + '\r';
		expect(await run.run('Stale')).toMatchObject({ status: 'runtime', error: { number: 5825 } });
		expect(await run.run('Oversize')).toMatchObject({ status: 'runtime', error: { number: 7 } });
	});

	it('walks Impress draw pages and group children, changing text via the presentation port', async () => {
		let text = 'Draft';
		let writes = 0;
		let locked = false;
		const title = {
			name: 'Title',
			get text() {
				return text;
			},
			async replaceText(value: string, signal?: AbortSignal) {
				if (locked || signal?.aborted) throw new VbaHostError(70);
				text = value;
				writes++;
			},
		};
		const host = impressVbaHost({
			name: () => 'Pitch.odp',
			writableText: true,
			pages: () => [{ name: 'Intro', shapes: [{ name: 'Group', children: [title] }] }],
		});
		const run = await load(
			host,
			`Function Edit() As String
Dim pages As Object, slide As Object, sh As Object
Set pages = ThisComponent.getDrawPages()
If Not pages.hasByName("Intro") Then Exit Function
Set slide = pages.getByIndex(0)
Set sh = slide.getByIndex(0).getByIndex(0)
sh.String = "Hello"
sh.getText().setString sh.getString() & "!"
Edit = pages.Count & ":" & slide.Name & ":" & slide.getCount() & ":" & sh.Name & ":" & ActivePresentation.Slides(1).Shapes(1).GroupItems(1).TextFrame.TextRange.Text
End Function
Sub NoEdit()
ThisComponent.DrawPages.getByName("Intro").getByIndex(0).getByIndex(0).setString "Locked"
End Sub`,
		);
		expect(await run.run('Edit')).toMatchObject({
			value: { t: 'string', v: '1:Intro:1:Title:Hello!' },
		});
		expect(text).toBe('Hello!');
		locked = true;
		expect(await run.run('NoEdit')).toMatchObject({ status: 'runtime', error: { number: 70 } });
		expect(writes).toBe(2);
	});
	it('bounds Impress access and refuses unsupported shapes and services', async () => {
		let writes = 0;
		const group: VbaOfficeShape = {
			name: 'Group',
			get children() {
				return [group];
			},
		};
		const run = await load(
			impressVbaHost({
				name: () => 'Pitch.odp',
				pages: () => [
					{
						name: 'Intro',
						shapes: [
							group,
							{
								name: 'Text',
								text: 'x'.repeat(1_000_001),
								replaceText: () => {
									writes++;
								},
							},
						],
					},
				],
			}),
			`Sub BadPage()
Debug.Print ThisComponent.DrawPages.getByIndex(-1).Name
End Sub
Sub BadShape()
Debug.Print ThisComponent.DrawPages.getByIndex(0).getByIndex(2).Name
End Sub
Sub NoText()
Debug.Print ThisComponent.DrawPages.getByIndex(0).getByIndex(0).String
End Sub
Sub ReadOnly()
ThisComponent.DrawPages.getByIndex(0).getByIndex(1).String = "x"
End Sub
Sub TooLarge()
Debug.Print ThisComponent.DrawPages.getByIndex(0).getByIndex(1).String
End Sub
Sub TooDeep()
Dim sh As Object, i As Long
Set sh = ThisComponent.DrawPages.getByIndex(0)
For i = 0 To 65
Set sh = sh.getByIndex(0)
Next i
End Sub
Sub Missing()
ThisComponent.store
End Sub`,
		);
		for (const [macro, number] of [
			['BadPage', 9],
			['BadShape', 9],
			['NoText', 438],
			['ReadOnly', 70],
			['TooLarge', 7],
			['TooDeep', 7],
			['Missing', 438],
		] as const)
			expect(await run.run(macro)).toMatchObject({ status: 'runtime', error: { number } });
		expect(writes).toBe(0);
	});
});
