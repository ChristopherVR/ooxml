// @vitest-environment jsdom
import { testVbaWorker } from '../vba/__fixtures__/worker';
import { afterEach, expect, it } from 'vitest';
import { undo } from 'prosemirror-history';
import JSZip from 'jszip';
import { loadDocx } from 'ooxml-core/docx';
import { plainBasicModule, VbaHostObjects, VbaRunner } from 'ooxml-core/vba/run';
import { buildBasicDocument } from '../../../core/vba/test-support/basic-package';
import { registerDocxEditor } from './index';
import type { EditorCore } from './editor-core';
import { documentVbaHost } from './vba-host';

registerDocxEditor();
afterEach(() => document.body.replaceChildren());

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
/** `properties` go into the first paragraph; `parts` are `styles` and `numbering` markup. */
async function mount(writer = false, properties = '', parts: Record<string, string> = {}) {
	const editor = document.createElement('docx-editor');
	document.body.append(editor);
	const core = (editor as unknown as { core: EditorCore }).core;
	if (writer) await editor.load(await buildBasicDocument(), 'Hello.odt');
	else {
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
		<w:body><w:p>${properties}
		<w:r><w:rPr><w:b/><w:rFonts w:ascii="Georgia"/><w:sz w:val="28"/></w:rPr><w:t>ab</w:t></w:r>
		<w:r><w:rPr><w:i/><w:rFonts w:ascii="Calibri"/><w:sz w:val="24"/></w:rPr><w:t>cd</w:t></w:r>
		</w:p><w:sectPr/></w:body></w:document>`,
		);
		const relations = Object.entries(parts).map(([name, xml]) => {
			zip.file(`word/${name}.xml`, `<w:${name} ${W}>${xml}</w:${name}>`);
			return `<Relationship Id="${name}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${name}" Target="${name}.xml"/>`;
		});
		zip.file(
			'word/_rels/document.xml.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relations.join('')}</Relationships>`,
		);
		editor.setLoadedDocument(await loadDocx(await zip.generateAsync({ type: 'uint8array' })));
	}
	const run = async (body: string, onDebug?: (line: string) => void) => {
		const objects = new VbaHostObjects();
		const binding = documentVbaHost(core, undefined, writer ? 'writer' : 'word')(objects);
		const lines: string[] = [];
		const runner = new VbaRunner({
			objects,
			start: testVbaWorker,
			debug: (line) => {
				lines.push(line.trim());
				onDebug?.(line.trim());
			},
		});
		try {
			const source = 'Sub Main()\n' + body + '\nEnd Sub';
			const module = writer
				? plainBasicModule('Test', source)
				: { kind: 'standard' as const, name: 'Test', source };
			expect((await runner.load({ ...binding, modules: [module] })).diagnostics).toEqual([]);
			return { result: await runner.run('Test.Main'), lines };
		} finally {
			runner.dispose();
		}
	};
	const view = core.view!;
	const savedRuns = async () => {
		const copy = await loadDocx(await editor.saveBytes());
		const paragraph = copy.model.blocks[0]!;
		if (!('runs' in paragraph)) throw new Error('Expected paragraph');
		return paragraph.runs;
	};
	return { editor, view, run, savedRuns };
}

it('applies effective mixed-font changes on a live Word range and saves them without moving the caret', async () => {
	const { editor, view, run, savedRuns } = await mount();
	const before = view.state.selection;
	const output = await run(`Dim r As Range, f As Font
Set r = ActiveDocument.Content
Set f = r.Font
Debug.Print f.Bold = wdUndefined
Debug.Print f.Italic = wdUndefined
Debug.Print f.Size = wdUndefined
Debug.Print f.Name = ""
Debug.Print ActiveDocument.Range(2,2).Font.Bold
f.Bold = wdToggle
f.Italic = wdToggle
f.Name = "Tahoma"
f.Size = 13.86
Debug.Print r.Font.Bold
Debug.Print r.Font.Italic
Debug.Print r.Font.Name
Debug.Print r.Font.Size`);
	expect(output).toMatchObject({
		result: { ok: true },
		lines: ['True', 'True', 'True', 'True', '0', '0', '-1', 'Tahoma', '13.5'],
	});
	expect(view.state.selection.eq(before)).toBe(true);
	expect(editor.dirty).toBe(true);
	const runs = await savedRuns();
	expect(runs.map((r) => r.text).join('')).toBe('abcd');
	for (const piece of runs)
		expect(piece).toMatchObject({
			bold: false,
			italic: true,
			fontFamily: 'Tahoma',
			fontSize: 13.5,
		});
});

it('limits a patch to the selected text and makes it a single undoable edit', async () => {
	const { view, run } = await mount();
	const initial = view.state.doc;
	expect(
		await run(`ActiveDocument.Range(1,3).Select
Selection.Font.Bold = True
Debug.Print Selection.Text
Debug.Print Selection.Font.Bold
Debug.Print ActiveDocument.Range(3,4).Font.Bold`),
	).toMatchObject({ result: { ok: true }, lines: ['bc', '-1', '0'] });
	expect(view.state.doc.eq(initial)).toBe(false);
	expect(undo(view.state, view.dispatch)).toBe(true);
	expect(view.state.doc.eq(initial)).toBe(true);
});

it('uses formatting on a visible insertion point when typing, without modifying existing text', async () => {
	const { run, savedRuns } = await mount();
	expect(
		await run(`Selection.SetRange 0,0
Selection.Font.Name = "Tahoma"
Selection.Font.Size = 16
Selection.Font.Italic = True
Debug.Print Selection.Font.Size
Selection.TypeText "New"
Debug.Print Selection.Start`),
	).toMatchObject({ result: { ok: true }, lines: ['16', '3'] });
	expect(await savedRuns()).toMatchObject([
		{ text: 'New', italic: true, fontFamily: 'Tahoma', fontSize: 16 },
		{ text: 'ab', bold: true, fontFamily: 'Georgia', fontSize: 14 },
		{ text: 'cd', italic: true, fontFamily: 'Calibri', fontSize: 12 },
	]);
});

it('formats existing Writer text through the live cursor and persists it in a DOCX copy', async () => {
	const { run, savedRuns } = await mount(true);
	expect(
		await run(`Dim c As Object
c = ThisComponent.Text.createTextCursor()
If Not c.goRight(3, True) Then Exit Sub
c.CharWeight = com.sun.star.awt.FontWeight.BOLD
c.CharPosture = com.sun.star.awt.FontSlant.ITALIC
c.CharFontName = "Georgia"
c.CharHeight = 14.5
Debug.Print c.CharWeight
Debug.Print c.CharPosture
Debug.Print c.CharFontName
Debug.Print c.CharHeight
Debug.Print c.String`),
	).toMatchObject({ result: { ok: true }, lines: ['150', '2', 'Georgia', '14.5', 'Hel'] });
	expect(await savedRuns()).toMatchObject([
		{ text: 'Hel', bold: true, italic: true, fontFamily: 'Georgia', fontSize: 14.5 },
		{ text: 'lo' },
	]);
});

it('leaves detached collapsed Word ranges unchanged and guards read-only edits', async () => {
	const { editor, view, run } = await mount();
	const initial = view.state.doc;
	expect(
		await run(`Dim r As Range
Set r = ActiveDocument.Range(2,2)
r.Font.Bold = True
r.Font.Italic = False
r.Font.Size = 18
r.Font.Name = "Tahoma"
Debug.Print r.Font.Bold
Debug.Print r.Font.Italic
Debug.Print r.Font.Size
Debug.Print r.Font.Name`),
	).toMatchObject({ result: { ok: true }, lines: ['0', '-1', '12', 'Calibri'] });
	editor.readOnly = true;
	expect((await run('ActiveDocument.Content.Font.Size = 16')).result).toMatchObject({
		ok: false,
		error: { number: 70 },
	});
	expect(view.state.doc).toBe(initial);
});

it.each(['r.InsertAfter "X"', 'r.InsertBefore "X"', 'r.Text = "X"'])(
	'inherits the preceding Word character on collapsed insertion %s',
	async (statement) => {
		const { run, savedRuns } = await mount();
		expect(
			(
				await run(
					'Dim r As Range\nSet r = ActiveDocument.Range(2,2)\nr.Font.Name = "Tahoma"\n' + statement,
				)
			).result.ok,
		).toBe(true);
		expect(await savedRuns()).toMatchObject([
			{ text: 'abX', fontFamily: 'Georgia', bold: true },
			{ text: 'cd', italic: true },
		]);
	},
);

const cursor = 'Dim c As Object\nc = ThisComponent.Text.createTextCursor()\n';
it.each([
	['gotoStart', 'c.String = "X"', 'XHello'],
	['gotoEnd', 'Call ThisComponent.Text.insertString(c,"X",False)', 'HelloX'],
])(
	'keeps Writer insertion properties at %s separate from the visible caret',
	async (side, insert, text) => {
		const { run, view, savedRuns } = await mount(true);
		const initial = view.state.doc;
		const output = await run(
			cursor +
				'c.' +
				side +
				'(False)\n' +
				`c.CharWeight = 150
c.CharPosture = 2
c.CharHeight = 15
c.CharFontName = "Georgia"
Debug.Print c.CharWeight
Debug.Print c.CharFontName
Debug.Print ThisComponent.Text.String
` +
				insert,
		);
		expect(output).toMatchObject({ result: { ok: true }, lines: ['150', 'Georgia', 'Hello'] });
		const runs = await savedRuns();
		expect(runs.map((r) => r.text).join('')).toBe(text);
		expect(runs.find((r) => r.text === 'X')).toMatchObject({
			fontFamily: 'Georgia',
			fontSize: 15,
			bold: true,
			italic: true,
		});
		expect(runs.find((r) => r.text === 'Hello')?.bold).not.toBe(true);
		expect(undo(view.state, view.dispatch)).toBe(true);
		expect(view.state.doc.eq(initial)).toBe(true);
	},
);

it.each([
	[1, 'Abc'],
	[4, '  '],
	[6, 'Def'],
] as const)('formats the Writer segment containing position %i', async (point, text) => {
	const { run, view, savedRuns } = await mount(true);
	const output = await run(
		'ThisComponent.Text.String = "Abc  Def."\n' +
			cursor +
			'If Not c.goRight(' +
			point +
			', False) Then Exit Sub\nc.CharWeight = 150\nDebug.Print c.isCollapsed()',
	);
	expect(output).toMatchObject({ result: { ok: true }, lines: ['True'] });
	const runs = await savedRuns();
	expect(
		runs
			.filter((run) => run.bold)
			.map((run) => run.text)
			.join(''),
	).toBe(text);
	expect(view.state.doc.textContent).toBe('Abc  Def.');
	expect(undo(view.state, view.dispatch)).toBe(true);
	expect(view.state.doc.textContent).toBe('Abc  Def.');
});

it('drops unconsumed Writer insertion properties after an external document edit', async () => {
	const { run, view, savedRuns } = await mount(true);
	const output = await run(
		cursor +
			`c.CharWeight = 150
Debug.Print "external"
c = ThisComponent.Text.createTextCursor()
Debug.Print c.CharWeight
c.String = "X"`,
		(line) => {
			if (line === 'external') view.dispatch(view.state.tr.insertText('!', 6));
		},
	);
	expect(output).toMatchObject({ result: { ok: true }, lines: ['external', '100'] });
	expect((await savedRuns()).some((run) => run.bold)).toBe(false);
});

it('formats a Word paragraph through its final mark without moving the selected text', async () => {
	const { editor, view, run } = await mount();
	expect(
		(
			await run(`Selection.SetRange 4,4
Selection.TypeParagraph
Selection.TypeText "Second"
Selection.SetRange 6,9`)
		).result,
	).toMatchObject({ ok: true });
	const before = view.state.selection;
	const initial = view.state.doc;
	expect(
		await run(`Dim f As ParagraphFormat
Set f = ActiveDocument.Range(3,5).ParagraphFormat
f.Alignment = wdAlignParagraphRight
f.SpaceBefore = 4.98
f.SpaceAfter = 2.5
Debug.Print Selection.Text
Debug.Print Selection.ParagraphFormat.Alignment
Debug.Print ActiveDocument.Paragraphs.SpaceAfter = wdUndefined
Debug.Print ActiveDocument.Paragraphs(1).SpaceBefore`),
	).toMatchObject({
		result: { ok: true },
		lines: ['eco', '0', 'True', '5'],
	});
	expect(view.state.selection.eq(before)).toBe(true);
	const { model } = await loadDocx(await editor.saveBytes());
	expect(model.blocks[0]).toMatchObject({
		align: 'right',
		spacingBeforeTwips: 100,
		spacingAfterTwips: 50,
	});
	expect(model.blocks[1]).not.toHaveProperty('spacingAfterTwips');
	for (let n = 0; n < 3; n++) expect(undo(view.state, view.dispatch)).toBe(true);
	expect(view.state.doc.eq(initial)).toBe(true);
	expect(view.state.selection.eq(before)).toBe(true);
});

it('converts Writer margins and distinguishes a logical start from explicit left alignment', async () => {
	const { editor, run } = await mount(true);
	expect(
		await run(`Dim t As Object, c As Object, p As Object
t = ThisComponent.Text
t.String = "AA" & Chr(13) & "BB"
c = t.createTextCursor()
p = t.createEnumeration().nextElement()
p.ParaAdjust = com.sun.star.style.ParagraphAdjust.LEFT
p.ParaBottomMargin = 254
c.goRight 3, True
Debug.Print IsEmpty(c.ParaAdjust)
Debug.Print IsEmpty(c.ParaTopMargin)
c.ParaAdjust = com.sun.star.style.ParagraphAdjust.END
c.ParaTopMargin = 300
Debug.Print p.ParaAdjust
Debug.Print IsEmpty(c.ParaTopMargin)
c.ParaBottomMargin = 254
Debug.Print c.ParaTopMargin`),
	).toMatchObject({
		result: { ok: true },
		lines: ['True', 'True', '6', 'True', '300'],
	});
	const { model } = await loadDocx(await editor.saveBytes());
	expect(model.blocks).toHaveLength(2);
	for (const p of model.blocks)
		expect(p).toMatchObject({
			align: 'right',
			justification: 'end',
			spacingBeforeTwips: 170,
			spacingAfterTwips: 144,
		});
});

it.each([
	'<w:spacing w:beforeAutospacing="1"/>',
	'<w:spacing w:afterLines="100"/>',
	'<w:jc w:val="distribute"/>',
])('keeps unsupported paragraph properties intact for %s', async (property) => {
	const { view, run } = await mount(false, '<w:pPr>' + property + '</w:pPr>');
	const initial = view.state.doc;
	expect((await run('Selection.ParagraphFormat.SpaceBefore = 10')).result).toMatchObject({
		ok: false,
		error: { number: 4605 },
	});
	expect(view.state.doc).toBe(initial);
});

const styled = {
	styles: `<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:pPr><w:keepNext/>
		<w:spacing w:line="276" w:lineRule="auto"/><w:ind w:start="720" w:hanging="360"/></w:pPr></w:style>`,
};

it('changes line spacing, indents and flow options of a style, saves and undoes them', async () => {
	const { editor, view, run } = await mount(
		false,
		'<w:pPr><w:pStyle w:val="Quote"/></w:pPr>',
		styled,
	);
	const initial = view.state.doc;
	const show =
		'Debug.Print .LineSpacingRule; .LineSpacing; .LeftIndent; .RightIndent; .FirstLineIndent; .KeepWithNext; .WidowControl\n';
	const output = await run(`With Selection.ParagraphFormat
${show}.LineSpacingRule = wdLineSpaceAtLeast
Debug.Print .LineSpacing
.LineSpacing = 20.02
.LeftIndent = -InchesToPoints(0.25)
.RightIndent = 9
.FirstLineIndent = 0
.KeepWithNext = False
.WidowControl = False
${show}End With`);
	expect(output).toMatchObject({
		result: { ok: true },
		lines: ['5  13.8  36  0 -18 -1 -1', '13.8', '3  20 -18  9  0  0  0'],
	});
	const { model } = await loadDocx(await editor.saveBytes());
	expect(model.blocks[0]).toMatchObject({
		...{ style: 'Quote', lineSpacingRule: 'atLeast', lineSpacingTwips: 400 },
		...{ indentStartTwips: -360, indentRightTwips: 180, firstLineTwips: 0 },
		...{ keepNext: false, widowControl: false },
	});
	for (let n = 0; n < 7; n++) expect(undo(view.state, view.dispatch)).toBe(true);
	expect(view.state.doc.eq(initial)).toBe(true);
});

it('writes a hanging indent, and one line rule for paragraphs that differ', async () => {
	const { editor, run } = await mount(
		false,
		'<w:pPr><w:spacing w:line="300" w:lineRule="exact"/></w:pPr>',
	);
	expect(
		await run(`Selection.SetRange 4,4
Selection.TypeParagraph
With ActiveDocument.Paragraphs(2)
.LineSpacingRule = wdLineSpaceDouble
.FirstLineIndent = -18
End With
With ActiveDocument.Content.ParagraphFormat
Debug.Print .LineSpacingRule = wdUndefined; .LineSpacing = wdUndefined
.LineSpacingRule = wdLineSpaceMultiple
Debug.Print .LineSpacingRule = wdUndefined
Debug.Print ActiveDocument.Paragraphs(1).LineSpacing; ActiveDocument.Paragraphs(2).LineSpacing
End With`),
	).toMatchObject({ result: { ok: true }, lines: ['TrueTrue', 'True', '15  24'] });
	const { model } = await loadDocx(await editor.saveBytes());
	expect(model.blocks).toMatchObject([
		{ lineSpacingRule: 'auto', lineSpacingTwips: 300 },
		{ lineSpacingRule: 'auto', lineSpacingTwips: 480, hangingTwips: 360 },
	]);
});

it('refuses to read an indent of a list, and sets it', async () => {
	const numbering = `<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>
		<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>`;
	const list = '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>';
	const { run } = await mount(false, list, { numbering });
	for (const member of ['LeftIndent', 'FirstLineIndent'])
		expect((await run(`Debug.Print Selection.ParagraphFormat.${member}`)).result).toMatchObject({
			ok: false,
			error: { number: 4605 },
		});
	expect(
		await run(`With Selection.ParagraphFormat
Debug.Print .RightIndent; .LineSpacing
.LeftIndent = 54
.FirstLineIndent = -27
Debug.Print .LeftIndent; .FirstLineIndent
End With`),
	).toMatchObject({ result: { ok: true }, lines: ['0  12', '54 -27'] });
});

it.each(['<w:bidi/>', '<w:ind w:leftChars="200" w:left="480"/>'])(
	'leaves the indents of %s alone',
	async (property) => {
		const { view, run } = await mount(false, `<w:pPr>${property}</w:pPr>`);
		const initial = view.state.doc;
		for (const statement of ['.LeftIndent = 10', 'Debug.Print .LeftIndent'])
			expect(
				(await run(`With Selection.ParagraphFormat\n${statement}\nEnd With`)).result,
			).toMatchObject({ ok: false, error: { number: 4605 } });
		expect(view.state.doc).toBe(initial);
		expect((await run('Selection.ParagraphFormat.LineSpacing = 18')).result.ok).toBe(true);
	},
);
