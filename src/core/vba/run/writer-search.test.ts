import { afterEach, describe, expect, it } from 'vitest';
import { basicVbaModule, VbaHostObjects, VbaRunner, writerVbaHost } from './index';
import { channel } from './test-channel';

const runs: VbaRunner[] = [];
afterEach(() => {
	for (const r of runs.splice(0)) r.dispose();
});

async function load(source: string, initial: string, editable = true, maxObjects?: number) {
	let text = initial;
	let writes = 0;
	const objects = new VbaHostObjects(maxObjects);
	const host = writerVbaHost({
		name: () => 'Search.odt',
		text: () => text,
		...(editable
			? {
					replaceText: ({ start, end }: { start: number; end: number }, value: string) => {
						writes++;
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
	return { runner, text: () => text, writes: () => writes };
}

describe('Writer literal search and replacement', () => {
	it('iterates whole words in either direction and returns Nothing at the boundary', async () => {
		const h = await load(
			`Function SearchText() As String
Dim d As Object, q As Object, hit As Object
Set d = ThisComponent
Set q = d.createSearchDescriptor()
q.setSearchString "cat"
q.SearchWords = True
q.SearchRegularExpression = False
Set hit = d.findFirst(q)
Do While Not hit Is Nothing
SearchText = SearchText & hit.String
Set hit = d.findNext(hit.End, q)
Loop
q.SearchBackwards = True
Set hit = d.findFirst(q)
SearchText = SearchText & ":" & hit.String
Set hit = d.findNext(hit.Start, q)
SearchText = SearchText & ":" & hit.String
End Function`,
			'cat catalog\rCAT\r',
		);
		expect(await h.runner.run('SearchText')).toMatchObject({
			ok: true,
			value: { t: 'string', v: 'catCAT:CAT:cat' },
		});
		expect(h.writes()).toBe(0);
	});

	it('keeps result ranges live across edits and uses literal replacement characters', async () => {
		const h = await load(
			`Function UpdateText() As String
Dim q As Object, hits As Object, changed As Long
Set q = ThisComponent.createReplaceDescriptor()
q.SearchString = "a.b"
q.SearchCaseSensitive = True
q.setReplaceString "$1"
Set hits = ThisComponent.findAll(q)
hits.getByIndex(0).String = "Longer"
UpdateText = hits.Count & ":" & hits.getByIndex(1).String
changed = ThisComponent.replaceAll(q)
UpdateText = UpdateText & ":" & changed & ":" & q.getSearchString() & ":" & q.getReplaceString()
End Function`,
			'a.b axb A.B a.b a.b\r',
		);
		expect(await h.runner.run('UpdateText')).toMatchObject({
			ok: true,
			value: { t: 'string', v: '3:a.b:2:a.b:$1' },
		});
		expect(h.text()).toBe('Longer axb A.B $1 $1\r');
		expect(h.writes()).toBe(3);
	});

	it('rejects descriptors and positions from other object types, unsupported modes and invalid result indices', async () => {
		const h = await load(
			`Sub Foreign()
Debug.Print ThisComponent.findAll(ActiveDocument.Content).Count
End Sub
Sub WrongPosition()
Debug.Print ThisComponent.findNext(ActiveDocument.Content,ThisComponent.createSearchDescriptor()).String
End Sub
Sub WrongDescriptor()
Debug.Print ThisComponent.replaceAll(ThisComponent.createSearchDescriptor())
End Sub
Sub Pattern()
ThisComponent.createSearchDescriptor().SearchRegularExpression = True
End Sub
Sub Missing()
Dim q As Object
Set q = ThisComponent.createSearchDescriptor()
q.SearchString = "absent"
Debug.Print ThisComponent.findAll(q).getByIndex(0).String
End Sub`,
			'Text\r',
		);
		for (const [macro, number] of [
			['Foreign', 13],
			['WrongPosition', 13],
			['WrongDescriptor', 13],
			['Pattern', 445],
			['Missing', 9],
		] as const)
			expect(await h.runner.run(macro)).toMatchObject({ status: 'runtime', error: { number } });
		expect(h.writes()).toBe(0);
	});

	it('counts live search results against the host object limit', async () => {
		const h = await load(
			`Sub Collect()
Dim q As Object
Set q = ThisComponent.createSearchDescriptor()
q.SearchString = "x"
Debug.Print ThisComponent.findAll(q).Count
End Sub`,
			'x'.repeat(100) + '\r',
			true,
			64,
		);
		expect(await h.runner.run('Collect')).toMatchObject({
			status: 'runtime',
			error: { number: 7 },
		});
		expect(h.writes()).toBe(0);
	});

	it('checks permissions, source size, replacement size and match count before editing', async () => {
		for (const [text, editable, number] of [
			['x', false, 70],
			['x'.repeat(257), true, 7],
			['x'.repeat(250), true, 7],
			['a'.repeat(1_000_001), true, 7],
		] as const) {
			const h = await load(
				`Sub ApplyChanges()
Dim q As Object
Set q = ThisComponent.createReplaceDescriptor()
q.SearchString = "x"
q.ReplaceString = String(4096, "a")
ThisComponent.replaceAll q
End Sub`,
				text + '\r',
				editable,
			);
			expect(await h.runner.run('ApplyChanges')).toMatchObject({
				status: 'runtime',
				error: { number },
			});
			expect(h.writes()).toBe(0);
		}
	});
});
