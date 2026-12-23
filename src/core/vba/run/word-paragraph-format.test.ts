import { expect, it } from 'vitest';
import { detectedBasicModule } from './basic-module';
import { VbaHostObjects } from './host-objects';
import { wordVbaHost } from './office-word';
import { writerVbaHost } from './writer-host';
import { VbaRunner } from './runner';
import { channel } from './test-channel';

async function run(body: string, writer = false, writable = true) {
	type Paragraph = ReturnType<NonNullable<Parameters<typeof wordVbaHost>[0]['paragraphFormat']>>;
	const flow = { keepNext: false, keepLines: true, pageBreakBefore: false, widowControl: true };
	const first: Paragraph = {
		...{ align: 'center', beforePt: 12, afterPt: 18, lineRule: 'multiple', linePt: 13.8 },
		...{ leftPt: 36, rightPt: 0, firstLinePt: -18, ...flow },
	};
	// The indents of this one come from a list.
	const second: Paragraph = {
		...{ align: 'justify', beforePt: 6, afterPt: 18, lineRule: 'multiple', linePt: 15 },
		...{ rightPt: 0, ...flow, keepNext: true },
	};
	let revision = {};
	const objects = new VbaHostObjects();
	const host = writer ? writerVbaHost : wordVbaHost;
	const bindings = host({
		name: () => 'Paragraphs',
		text: () => 'AA\rBB\r',
		selection: () => ({ start: 3, end: 3 }),
		revision: () => revision,
		paragraphFormat({ start, end }) {
			if (start >= 3) return second;
			if (end < 3) return first;
			const common: Record<string, unknown> = {};
			for (const key of Object.keys(first) as (keyof Paragraph)[])
				if (key in second) common[key] = first[key] === second[key] ? first[key] : null;
			return common as Paragraph;
		},
		...(writable && {
			formatParagraph({ start, end }, patch) {
				if (start < 3) Object.assign(first, patch);
				if (end >= 3) Object.assign(second, patch);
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
		return { result: await runner.run('Test.Main'), lines, first, second };
	} finally {
		runner.dispose();
	}
}

it('formats live ranges, paragraph collections and the active paragraph in points', async () => {
	expect(
		await run(`Dim f As ParagraphFormat
Set f = ActiveDocument.Range(0,3).ParagraphFormat
Debug.Print ActiveDocument.Content.ParagraphFormat.Alignment = wdUndefined
Debug.Print ActiveDocument.Paragraphs.SpaceBefore = wdUndefined
Debug.Print ActiveDocument.Paragraphs.Format.SpaceAfter
Debug.Print f.Alignment
Debug.Print Selection.ParagraphFormat.Alignment
f.SpaceBefore = 1.13
ActiveDocument.Paragraphs(1).Alignment = wdAlignParagraphLeft
Selection.ParagraphFormat.Alignment = wdAlignParagraphRight
Debug.Print f.Alignment
Debug.Print Selection.Paragraphs.First.Format.Alignment
ActiveDocument.Paragraphs.Format.SpaceAfter = 9
f.SpaceAfter = wdUndefined`),
	).toMatchObject({
		result: { ok: true },
		lines: ['True', 'True', '18', '1', '3', '0', '2'],
		first: { align: 'left', beforePt: 1.15, afterPt: 9 },
		second: { align: 'right', beforePt: 6, afterPt: 9 },
	});
});

it('includes the paragraph at the Writer cursor end and converts hundredths of mm through twips', async () => {
	expect(
		await run(
			`Dim c As Object, p As Object
c = ThisComponent.Text.createTextCursor()
c.goRight 3, True
Debug.Print IsEmpty(c.ParaAdjust)
Debug.Print IsEmpty(c.ParaTopMargin)
Debug.Print IsEmpty(c.ParaBottomMargin)
p = ThisComponent.Text.createEnumeration().nextElement()
p.ParaAdjust = com.sun.star.style.ParagraphAdjust.BLOCK
Debug.Print c.ParaAdjust
c.ParaTopMargin = 254
c.ParaBottomMargin = 1
Debug.Print p.ParaTopMargin
Debug.Print c.ParaBottomMargin
c.ParaAdjust = com.sun.star.style.ParagraphAdjust.CENTER
Debug.Print p.ParaAdjust
c.collapseToEnd()
c.ParaAdjust = com.sun.star.style.ParagraphAdjust.END`,
			true,
		),
	).toMatchObject({
		result: { ok: true },
		lines: ['True', 'True', 'True', '2', '254', '2', '3'],
		first: { align: 'center', beforePt: 7.2, afterPt: 0.05 },
		second: { align: 'end', beforePt: 7.2, afterPt: 0.05 },
	});
});

it.each([
	['ActiveDocument.Paragraphs.SpaceAfter = -1', false, 5149],
	['Selection.ParagraphFormat.SpaceBefore = 1585', false, 5149],
	['Selection.ParagraphFormat.Alignment = -1', false, 5148],
	['ActiveDocument.Content.ParagraphFormat.Alignment = 4', false, 4605],
	['ThisComponent.Text.Start.ParaAdjust = 4', true, 5],
	['ThisComponent.Text.Start.ParaTopMargin = -1', true, 5],
	['ThisComponent.Text.Start.ParaBottomMargin = 60000', true, 5],
] as const)('refuses unsupported properties in %s before writing', async (body, writer, number) => {
	expect(await run(body, writer)).toMatchObject({
		result: { ok: false, error: { number } },
		first: { align: 'center', beforePt: 12, afterPt: 18 },
		second: { align: 'justify', beforePt: 6, afterPt: 18 },
	});
});

it('requires a writable host', async () => {
	expect((await run('ActiveDocument.Paragraphs.Alignment = 0', false, false)).result).toMatchObject(
		{ ok: false, error: { number: 70 } },
	);
});

it('reads line spacing, indents and flow options, and wdUndefined where paragraphs differ', async () => {
	expect(
		await run(`With ActiveDocument.Paragraphs(1)
Debug.Print .LineSpacingRule = wdLineSpaceMultiple; .LineSpacing; .LeftIndent; .RightIndent; .FirstLineIndent
Debug.Print .KeepWithNext; .KeepTogether; .PageBreakBefore; .WidowControl
End With
With ActiveDocument.Content.ParagraphFormat
Debug.Print .LineSpacingRule; .LineSpacing = wdUndefined; .RightIndent; .KeepWithNext = wdUndefined; .KeepTogether
End With`),
	).toMatchObject({
		result: { ok: true },
		lines: ['True 13.8  36  0 -18', '0 -1  0 -1', '5 True 0 True-1'],
	});
});

it('sets line spacing, indents and flow options in points', async () => {
	expect(
		await run(`With ActiveDocument.Paragraphs(1)
.LineSpacingRule = wdLineSpaceExactly
.LineSpacing = LinesToPoints(1.5)
.LeftIndent = InchesToPoints(0.5)
.RightIndent = Application.CentimetersToPoints(Centimeters:=2.54)
.FirstLineIndent = -MillimetersToPoints(12.7)
.KeepWithNext = True
.KeepTogether = 0
.PageBreakBefore = wdUndefined
.WidowControl = False
End With
Selection.ParagraphFormat.LineSpacingRule = wdLineSpace1pt5
Debug.Print Selection.ParagraphFormat.LineSpacing`),
	).toMatchObject({
		result: { ok: true },
		lines: ['18'],
		first: {
			...{ lineRule: 'exactly', linePt: 18, leftPt: 36, rightPt: 72, firstLinePt: -36 },
			...{ keepNext: true, keepLines: false, pageBreakBefore: false, widowControl: false },
		},
		second: { lineRule: 'oneAndHalf', linePt: 18 },
	});
});

it.each([
	['LineSpacing = 0', 5149],
	['LineSpacing = 1585', 5149],
	['LeftIndent = -1585', 5149],
	['FirstLineIndent = 1585', 5149],
	['LineSpacingRule = 6', 5],
	['KeepWithNext = "x"', 13],
])('refuses %s', async (statement, number) => {
	const { result, second } = await run('Selection.ParagraphFormat.' + statement);
	expect(result).toMatchObject({ ok: false, error: { number } });
	expect(second).toMatchObject({ lineRule: 'multiple', linePt: 15, keepNext: true });
});

it('reports an indent the host cannot tell instead of a number', async () => {
	for (const member of ['LeftIndent', 'FirstLineIndent'])
		expect((await run(`Debug.Print Selection.ParagraphFormat.${member}`)).result).toMatchObject({
			ok: false,
			error: { number: 4605 },
		});
});
