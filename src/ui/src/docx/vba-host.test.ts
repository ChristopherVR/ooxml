// @vitest-environment jsdom
import { testVbaWorker } from '../vba/__fixtures__/worker';
import { afterEach, expect, it } from 'vitest';
import JSZip from 'jszip';
import { EditorState } from 'prosemirror-state';
import { history, undo } from 'prosemirror-history';
import { EditorView } from 'prosemirror-view';
import { loadDocx } from 'ooxml-core/docx';
import { VbaRunner, VbaHostObjects, basicVbaModule } from 'ooxml-core/vba/run';
import { modelToDoc, docToModel } from './model-adapter';
import type { EditorCore } from './editor-core';
import { documentVbaHost } from './vba-host';
import { bodyStory } from './vba-story';

const views: EditorView[] = [];
afterEach(() => {
	for (const view of views.splice(0)) view.destroy();
	document.body.replaceChildren();
});
const mark = '\r\u0007';
const original = 'A' + mark + 'B' + mark + mark + 'C' + mark + 'D' + mark + mark + '\r';
async function setup(mode = 'plain') {
	const zip = new JSZip();
	const p = (text: string) => '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>' + text + '</w:t></w:r></w:p>';
	const cell = (text: string) => '<w:tc>' + p(text) + '</w:tc>';
	const merge = (text: string, type: string) =>
		'<w:tc><w:tcPr><w:vMerge w:val="' + type + '"/></w:tcPr>' + p(text) + '</w:tc>';
	const table = (firstRow: string) =>
		'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="2500"/></w:tblGrid>' +
		'<w:tr>' +
		firstRow +
		'</w:tr><w:tr>' +
		(mode === 'vertical' ? merge('', 'continue') : cell('C')) +
		(mode === 'trailing' ? merge('', 'continue') : cell('D')) +
		'</w:tr></w:tbl>';
	const cases: Record<string, string> = {
		vertical: merge('A', 'restart') + cell('B'),
		trailing: cell('A') + merge('B', 'restart'),
		gap: cell('A'),
		merge: '<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>' + p('A') + '</w:tc>',
		nested: '<w:tc>' + p('A') + table(cell('I') + cell('J')) + p('K') + '</w:tc>' + cell('B'),
		multi: '<w:tc>' + p('A') + p('X') + '</w:tc>' + cell('B'),
		control:
			'<w:sdt><w:sdtPr><w:id w:val="71"/><w:lock w:val="sdtContentLocked"/></w:sdtPr><w:sdtContent>' +
			cell('A') +
			'</w:sdtContent></w:sdt>' +
			cell('B'),
	};
	const first = cases[mode] ?? cell('A') + cell('B');
	zip.file(
		'word/document.xml',
		'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
			(mode === 'surrounded' ? p('Before') : '') +
			table(first) +
			(mode === 'surrounded' ? p('After') : '') +
			'<w:sectPr/></w:body></w:document>',
	);
	const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const doc = modelToDoc(loaded.model);
	const view = new EditorView(document.body, {
		state: EditorState.create({ doc, plugins: [history()] }),
		handleScrollToSelection: () => true,
	});
	views.push(view);
	const core = {
		view,
		model:
			mode === 'protected' ? { ...loaded.model, protection: { enforced: true } } : loaded.model,
		shell: {},
		canEditBody: () => mode !== 'readonly',
		targetView: () => view,
		collab: { active: mode === 'collab' },
		recordsChanges: () => mode === 'tracked',
		loadGeneration: 1,
	} as unknown as EditorCore;
	const run = async (body: string, dialect: 'word' | 'writer' = 'word') => {
		const objects = new VbaHostObjects();
		const host = documentVbaHost(core, undefined, dialect)(objects);
		const lines: string[] = [];
		const runner = new VbaRunner({
			objects,
			debug: (line) => lines.push(line.trim()),
			start: testVbaWorker,
		});
		try {
			const source = 'Sub Main()\n' + body + '\nEnd Sub';
			const module =
				dialect === 'writer'
					? basicVbaModule('Test', 'Option VBASupport 1\n' + source)
					: { kind: 'standard' as const, name: 'Test', source };
			expect((await runner.load({ ...host, modules: [module] })).diagnostics).toEqual([]);
			return { result: await runner.run('Test.Main'), lines };
		} finally {
			runner.dispose();
		}
	};
	const save = () => loaded.save(docToModel(view.state.doc, loaded.model, doc));
	return { view, doc, run, save };
}

it('matches Word logical cell and row positions on a real two-by-two DOCX table', async () => {
	const { run, doc } = await setup();
	expect(bodyStory(doc).text).toBe(original);
	const output = await run(
		'Dim t As Table, c As Cell\nSet t = ActiveDocument.Tables(1)\n' +
			'Debug.Print ActiveDocument.Content.End\nDebug.Print ActiveDocument.Content.Cells.Count\nDebug.Print t.Range.End\nDebug.Print t.Range.Cells.Count\n' +
			'Debug.Print t.Rows(1).Range.End\nDebug.Print t.Rows(1).Range.Text\n' +
			'For Each c In t.Range.Cells\nDebug.Print c.Range.Start & "-" & c.Range.End\nNext c\n' +
			't.Rows(2).Select\nDebug.Print Selection.Start & "-" & Selection.End\nDebug.Print Selection.Text',
	);
	expect(output).toMatchObject({
		result: { ok: true },
		lines: [
			'11',
			'1',
			'10',
			'4',
			'5',
			'A' + mark + 'B' + mark + mark,
			'0-2',
			'2-4',
			'5-7',
			'7-9',
			'5-10',
			'C' + mark + 'D' + mark + mark,
		],
	});
});

it('edits only the selected cell, saves bold text, reopens, and undoes the transaction', async () => {
	const { run, doc, view, save } = await setup();
	const output = await run(
		'ActiveDocument.Tables(1).Cell(1,2).Select\nDebug.Print Selection.Text\n' +
			'Selection.TypeText "Then"\nDebug.Print Selection.Start\nDebug.Print Selection.End',
	);
	expect(output).toMatchObject({ result: { ok: true }, lines: ['B' + mark, '6', '6'] });
	const bytes = await save();
	const reopened = modelToDoc((await loadDocx(bytes)).model);
	expect(bodyStory(reopened).text).toBe(original.replace('B', 'Then'));
	const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
	expect(xml).toMatch(/<w:b\b[^>]*\/><\/w:rPr><w:t[^>]*>Then<\/w:t>/);
	expect(undo(view.state, view.dispatch)).toBe(true);
	expect(view.state.doc.eq(doc)).toBe(true);
});

it('formats one selected cell without losing its logical end marker or changing neighbours', async () => {
	const { run, doc, view } = await setup();
	expect(
		await run(`ActiveDocument.Tables(1).Cell(1,1).Select
Selection.Font.Bold = False
Debug.Print Selection.Text
Debug.Print Selection.Font.Bold
Debug.Print ActiveDocument.Tables(1).Cell(1,2).Range.Font.Bold`),
	).toMatchObject({
		result: { ok: true },
		lines: ['A' + mark, '0', '-1'],
	});
	expect(bodyStory(view.state.doc).text).toBe(original);
	expect(undo(view.state, view.dispatch)).toBe(true);
	expect(view.state.doc.eq(doc)).toBe(true);
});

it('formats a single cell paragraph without losing its logical mark and rejects cross-cell ranges', async () => {
	const { run, doc, view } = await setup();
	expect(
		await run(`ActiveDocument.Tables(1).Cell(1,1).Select
Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
Debug.Print Selection.Text
Debug.Print Selection.ParagraphFormat.Alignment
Debug.Print ActiveDocument.Tables(1).Cell(1,2).Range.ParagraphFormat.Alignment`),
	).toMatchObject({
		result: { ok: true },
		lines: ['A' + mark, '1', '0'],
	});
	expect(await run('ActiveDocument.Tables(1).Range.ParagraphFormat.SpaceAfter = 4')).toMatchObject({
		result: { ok: false, error: { number: 4605 } },
	});
	expect(undo(view.state, view.dispatch)).toBe(true);
	expect(view.state.doc.eq(doc)).toBe(true);
});

it('rejects paragraph formatting across an embedded table before changing either endpoint', async () => {
	const { run, doc, view } = await setup('surrounded');
	expect(await run('ActiveDocument.Content.ParagraphFormat.SpaceAfter = 5')).toMatchObject({
		result: { ok: false, error: { number: 4605 } },
	});
	expect(view.state.doc).toBe(doc);
});

it('uses the opt-in Writer host to replace multiple paragraphs within the same cell', async () => {
	const { run, save } = await setup('multi');
	const output = await run(
		'Dim t As Object, c As Object\nSet t = ThisComponent.TextTables.getByName("Table1")\n' +
			'Set c = t.getCellByName("A1")\nDebug.Print Len(c.String)\nc.String = "First"\n' +
			'Debug.Print t.getCellByPosition(0,0).String',
		'writer',
	);
	expect(output).toMatchObject({ result: { ok: true }, lines: ['3', 'First'] });
	const reopened = modelToDoc((await loadDocx(await save())).model);
	expect(bodyStory(reopened).text).toBe(original.replace('A', 'First'));
});

it.each([
	['gap', 4605],
	['nested', 4605],
	['control', 4605],
	['tracked', 4605],
	['readonly', 70],
	['protected', 70],
	['collab', 70],
] as const)('leaves %s documents unchanged', async (mode, number) => {
	const { run, doc, view } = await setup(mode);
	expect(await run('ActiveDocument.Tables(1).Cell(1,1).Range.Text = "unsafe"')).toMatchObject({
		result: { ok: false, error: { number } },
	});
	expect(await run('ActiveDocument.Tables(1).Cell(1,1).Range.Font.Italic = True')).toMatchObject({
		result: { ok: false, error: { number: mode === 'tracked' ? 70 : number } },
	});
	expect(
		await run('ActiveDocument.Tables(1).Cell(1,1).Range.ParagraphFormat.SpaceBefore = 5'),
	).toMatchObject({
		result: { ok: false, error: { number: mode === 'tracked' ? 70 : number } },
	});
	expect(view.state.doc).toBe(doc);
});

it('uses physical cells in an uneven row and preserves gridSpan through typing, save and undo', async () => {
	const { run, view, doc, save } = await setup('merge');
	expect(
		await run(`Dim t As Table
Set t = ActiveDocument.Tables(1)
Debug.Print t.Uniform
Debug.Print t.Rows.Count
Debug.Print t.Columns.Count
Debug.Print t.Rows(1).Cells.Count
Debug.Print t.Rows(1).Range.Text
Debug.Print t.Rows(1).Cells.Last.Next.Range.Text
Debug.Print t.Cell(2,1).Previous.Range.Text
t.Cell(1,1).Select
Selection.TypeText "Heading"
Debug.Print t.Range.Cells.Count`),
	).toMatchObject({
		result: { ok: true },
		lines: ['False', '2', '2', '1', 'A' + mark + mark, 'C' + mark, 'A' + mark, '3'],
	});
	const bytes = await save();
	const restored = modelToDoc((await loadDocx(bytes)).model);
	expect(bodyStory(restored).text).toBe(original.replace('A' + mark + 'B', 'Heading'));
	expect(restored.firstChild?.firstChild?.firstChild?.attrs.colspan).toBe(2);
	expect(undo(view.state, view.dispatch)).toBe(true);
	expect(view.state.doc.eq(doc)).toBe(true);
});

it.each(['vertical', 'trailing'])(
	'keeps the hidden %s continuation marker and skips it in navigation',
	async (mode) => {
		const { run, view, doc, save } = await setup(mode);
		const first = mode === 'vertical';
		const column = first ? 1 : 2;
		const final = first ? 'D' : 'C';
		expect(
			await run(`Dim t As Table
Set t = ActiveDocument.Tables(1)
Debug.Print t.Uniform
Debug.Print t.Range.End
Debug.Print t.Range.Cells.Count
Debug.Print t.Columns(${column}).Cells.Count
Debug.Print t.Columns(${3 - column}).Cells.Count
Debug.Print t.Cell(1,2).Next.Range.Text
Debug.Print t.Range.Cells.Last.Previous.Range.Text
Debug.Print t.Range.Cells.Last.Range.Start
t.Cell(2,${3 - column}).Select
Debug.Print Selection.Information(wdStartOfRangeColumnNumber)
Selection.TypeText "New"
t.Select
Debug.Print Selection.Text`),
		).toMatchObject({
			result: { ok: true },
			lines: [
				'False',
				'9',
				'3',
				'1',
				'2',
				final + mark,
				'B' + mark,
				first ? '6' : '5',
				String(3 - column),
				original
					.replace(first ? 'C' : 'D', '')
					.replace(final, 'New')
					.slice(0, -1),
			],
		});
		const bytes = await save();
		const restored = modelToDoc((await loadDocx(bytes)).model);
		expect(bodyStory(restored).text).toBe(
			original.replace(first ? 'C' : 'D', '').replace(final, 'New'),
		);
		expect(restored.firstChild?.firstChild?.child(column - 1).attrs.rowspan).toBe(2);
		expect(undo(view.state, view.dispatch)).toBe(true);
		expect(view.state.doc.eq(doc)).toBe(true);
	},
);

it.each([
	['merge', 'Columns(1).Cells.Count', 5992],
	['merge', 'Cell(1,2).Range.Text', 5941],
	['vertical', 'Rows(1).Range.Text', 5991],
	['vertical', 'Cell(2,1).Range.Text', 5941],
] as const)('rejects unavailable %s table addresses %s', async (mode, path, number) => {
	const { run, doc, view } = await setup(mode);
	expect(await run('Debug.Print ActiveDocument.Tables(1).' + path)).toMatchObject({
		result: { ok: false, error: { number } },
	});
	expect(view.state.doc).toBe(doc);
});

it.each(['merge', 'vertical'])(
	'edits visible Writer cells by name and physical position in a %s table',
	async (mode) => {
		const { run, view, doc, save } = await setup(mode);
		const merged = mode === 'merge';
		const source =
			'Dim t As Object, c As Object\nSet t = ThisComponent.TextTables.getByIndex(0)\n' +
			'Set c = t.getCellByPosition(1,1)\nDebug.Print c.CellName\n' +
			't.getCellByName("A1").String = "Header"\n' +
			'Debug.Print c.String\nc.String = "Body"\nDebug.Print t.getCellByPosition(0,0).RowSpan';
		expect(await run(source, 'writer')).toMatchObject({
			result: { ok: true },
			lines: ['B2', 'D', merged ? '1' : '2'],
		});
		const restored = modelToDoc((await loadDocx(await save())).model);
		expect(bodyStory(restored).text).toBe(
			original
				.replace(merged ? 'A' + mark + 'B' : 'A', 'Header')
				.replace('D', 'Body')
				.replace('C', merged ? 'C' : ''),
		);
		expect(restored.firstChild?.firstChild?.firstChild?.attrs[merged ? 'colspan' : 'rowspan']).toBe(
			2,
		);
		expect(undo(view.state, view.dispatch)).toBe(true);
		expect(undo(view.state, view.dispatch)).toBe(true);
		expect(view.state.doc.eq(doc)).toBe(true);
	},
);
