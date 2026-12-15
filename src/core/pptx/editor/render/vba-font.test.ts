import { expect, it } from 'vitest';
import { presentationFontRead, presentationFontPatch } from './vba-font';
import type { TextPptxElement } from '../../core/types';
import { VbaHostError, VbaHostObjects } from '../../../vba/run/host-objects';
import { powerPointVbaHost, type VbaOfficeShape } from '../../../vba/run/office-documents';
import { impressVbaHost } from '../../../vba/run/impress-host';
import { channel } from '../../../vba/run/test-channel';
import { VbaRunner } from '../../../vba/run/runner';
import { plainBasicModule } from '../../../vba/run/basic-module';

function box(): TextPptxElement {
	return {
		type: 'text',
		id: 'body',
		x: 0,
		y: 0,
		width: 200,
		height: 50,
		text: 'Hello World',
		textStyle: { fontFamily: 'Calibri', fontSize: 24 },
		textSegments: [
			{
				text: 'Hello',
				style: {
					fontFamily: 'Tahoma',
					fontSize: 32,
					bold: true,
					italic: true,
					underline: true,
					color: '#112233',
				},
			},
			{ text: ' World', style: { fontFamily: 'Calibri', fontSize: 24, color: '#445566' } },
		],
	};
}

async function run(body: string, basic = false, writable = true) {
	let item = box();
	const shape: VbaOfficeShape = {
		name: 'Caption',
		get text() {
			return item.text!;
		},
		font: {
			read(span) {
				const state = presentationFontRead(item, span);
				if (!state) throw new VbaHostError(438);
				return state;
			},
			apply(span, patch) {
				const update = presentationFontPatch(item, span, patch);
				if (!update) throw new VbaHostError(70);
				item = { ...item, ...update } as TextPptxElement;
			},
		},
	};
	const objects = new VbaHostObjects();
	const bind = basic ? impressVbaHost : powerPointVbaHost;
	const bindings = bind({
		name: () => 'Talk',
		pages: () => [{ name: 'First', shapes: [shape] }],
		writableText: writable,
	})(objects);
	const lines: string[] = [];
	const runner = new VbaRunner({ objects, start: channel, debug: (t) => lines.push(t.trim()) });
	try {
		const setup = basic
			? 'Dim s As Object, c As Object\ns = ThisComponent.DrawPages.getByIndex(0).getByIndex(0)\nc = s.Text.createTextCursor()'
			: 'Dim r As TextRange, f As Font\nSet r = ActivePresentation.Slides(1).Shapes(1).TextFrame.TextRange\nSet f = r.Font';
		const source = 'Sub Main()\n' + setup + '\n' + body + '\nEnd Sub';
		const module = basic
			? plainBasicModule('Test', source)
			: { name: 'Test', kind: 'standard' as const, source };
		expect((await runner.load({ ...bindings, modules: [module] })).diagnostics).toEqual([]);
		return { result: await runner.run('Test.Main'), lines, item };
	} finally {
		runner.dispose();
	}
}

it('reads PowerPoint mixed values and updates ranges and hits in place', async () => {
	const output = await run(`Debug.Print f.Name = ""
Debug.Print f.Bold = msoTriStateMixed
Debug.Print f.Italic
Debug.Print f.Size
Debug.Print f.Underline
f.Bold = msoTriStateToggle
Debug.Print f.Bold
r.Characters(7,5).Font.Name = "Georgia"
r.Find("World").Font.Size = 11.125
r.Words(2).Font.Underline = msoTrue
Debug.Print r.Characters(7,5).Font.Size
Debug.Print r.Text`);
	expect(output).toMatchObject({
		result: { ok: true },
		lines: ['True', 'True', '-2', '24', '-1', '0', '11.13', 'Hello World'],
	});
	expect(output.item.textSegments).toMatchObject([
		{ text: 'Hello', style: { bold: false, italic: true, fontFamily: 'Tahoma', color: '#112233' } },
		{ text: ' ', style: { bold: false, fontFamily: 'Calibri', color: '#445566' } },
		{
			text: 'World',
			style: { bold: false, fontFamily: 'Georgia', underline: true, color: '#445566' },
		},
	]);
});

it('uses explicit cursor styles without discarding them on Impress default changes', async () => {
	const output = await run(
		`c.gotoEnd True
Debug.Print c.getPropertyState("CharWeight") = com.sun.star.beans.PropertyState.AMBIGUOUS_VALUE
c.gotoStart False
c.goRight 5,True
Debug.Print c.String
c.CharWeight = com.sun.star.awt.FontWeight.NORMAL
c.CharPosture = com.sun.star.awt.FontSlant.NONE
c.CharHeight = 22
c.CharFontName = "Verdana"
c.CharUnderline = com.sun.star.awt.FontUnderline.NONE
s.CharFontName = "Georgia"
Debug.Print c.CharWeight
Debug.Print c.CharPosture
Debug.Print c.CharUnderline
Debug.Print c.CharHeight
Debug.Print c.CharFontName
Debug.Print s.CharFontName
c.gotoEnd False
c.goLeft 5,True
Debug.Print c.CharFontName`,
		true,
	);
	expect(output).toMatchObject({
		result: { ok: true },
		lines: ['True', 'Hello', '100', '0', '0', '22', 'Verdana', 'Georgia', 'Georgia'],
	});
});

it.each([
	['f.Size = 4001', false, true, 5],
	['f.Name = ""', false, true, 5],
	['r.Characters(1,0).Font.Italic = True', false, true, 5],
	['f.Bold = True', false, false, 70],
	['c.CharHeight = 12', true, true, 5],
	['s.CharWeight = 115', true, true, 5],
	['s.CharUnderline = 2', true, true, 5],
	['s.CharHeight = 14.25', true, true, 5],
	['c.gotoEnd True\nDebug.Print c.CharHeight', true, true, 438],
	['s.CharFontName = "Tahoma"', true, false, 70],
] as const)(
	'refuses %s without mutating text or formatting',
	async (body, basic, writable, number) => {
		const output = await run(body, basic, writable);
		expect(output.result).toMatchObject({ ok: false, error: { number } });
		expect(output.item).toEqual(box());
	},
);

it('keeps unrelated styles and one paragraph metadata owner when splitting a run', () => {
	const item = box();
	const segment = item.textSegments![0]!;
	segment.paragraphLevel = 2;
	segment.style.latinFontThemeToken = '+mn-lt';
	segment.style.eastAsiaFont = 'Meiryo';
	const before = structuredClone(item);
	const patch = presentationFontPatch(
		item,
		{ start: 1, end: 4 },
		{ family: 'Georgia' },
	) as Partial<TextPptxElement>;
	expect(item).toEqual(before);
	expect(patch.textSegments?.map((s) => [s.text, s.paragraphLevel])).toEqual([
		['H', 2],
		['ell', undefined],
		['o', undefined],
		[' World', undefined],
	]);
	expect(patch.textSegments?.[1]?.style).toMatchObject({
		fontFamily: 'Georgia',
		latinFontThemeToken: undefined,
		eastAsiaFont: 'Meiryo',
		bold: true,
	});
	expect(patch.textSegments?.[3]).toBe(item.textSegments![1]);
});

it('refuses unsupported content, bad boundaries, locks and excessive run counts', () => {
	for (const item of [
		{ ...box(), locks: { noTextEdit: true } },
		{ ...box(), linkedTxbxId: 7 },
		{ ...box(), textSegments: [{ text: 'Hello World', style: {}, fieldType: 'slidenum' }] },
		{ ...box(), textSegments: [{ text: 'Hello World', style: {}, equationXml: {} }] },
		{ ...box(), textSegments: [{ text: 'Hello World', style: {}, rubyText: 'hello' }] },
		{ ...box(), textSegments: Array.from({ length: 4097 }, () => ({ text: '', style: {} })) },
		{ ...box(), text: '🌏', textSegments: undefined },
	] satisfies TextPptxElement[])
		expect(presentationFontPatch(item, { start: 0, end: 1 }, { bold: true })).toBeUndefined();
});
