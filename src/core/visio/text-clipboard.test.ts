import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, shape as shapeXml } from './test-fixtures';
import { readVisioTextHtml, visioTextHtml } from './text-clipboard';
import type { VisioShape } from './model';
import { visioDraftShape, visioFormatChanges, visioFormatRange, visioTextShape } from './ui';

const ALONE = { first: true, last: true };
const plain = {
	bold: false,
	italic: false,
	underline: false,
	strikethrough: false,
	textPosition: 'normal',
};
const LETTERS = {
	fontFamily: 'Arial',
	fontSize: 1 / 6,
	color: '#000000',
	horizontalAlign: 'center',
};
/** A shape as it is drawn: without text, so without runs and paragraphs. */
const EMPTY = {
	text: { ...LETTERS, margins: {}, plainText: '', runs: [], paragraphs: [] },
} as unknown as VisioShape;
const TYPED = { type: 'replace-plain-text' } as const;
const paragraphs = (html: string, place: Parameters<typeof readVisioTextHtml>[1] = ALONE) =>
	readVisioTextHtml(html, place)!.spans.flatMap((span) => (span.paragraph ? [span.paragraph] : []));

describe('formatted text from the clipboard', () => {
	it('takes the formats a shape can store', () => {
		const html =
			'<p style="text-align:center"><b>a</b><i style="color:#F00;font-size:20pt">b</i>' +
			'<span style="font-family:Consolas"><u>c</u><s>d</s></span><sup>e</sup></p>';
		const { text, spans } = readVisioTextHtml(html, ALONE)!;
		expect(text).toBe('abcde');
		expect(spans).toEqual([
			{ start: 0, end: 1, patch: { ...plain, bold: true } },
			{ start: 1, end: 2, patch: { ...plain, italic: true, fontColor: '#ff0000', fontSize: 20 } },
			{ start: 2, end: 3, patch: { ...plain, underline: true, fontFamily: 'Consolas' } },
			{ start: 3, end: 4, patch: { ...plain, strikethrough: true, fontFamily: 'Consolas' } },
			{ start: 4, end: 5, patch: { ...plain, textPosition: 'superscript' } },
			{
				start: 0,
				end: 5,
				patch: {},
				paragraph: { horizontalAlign: 'center', bulletStyle: 0 },
			},
		]);
	});

	it('makes bullets of lists, and text of the numbers that Visio has no list for', () => {
		const list = '<ul><li>a</li></ul><ol start="3" type="a"><li>c</li><li>d</li></ol>';
		expect(readVisioTextHtml(list, ALONE)!.text).toBe('a\nc.\tc\nd.\td');
		expect(paragraphs(list)).toEqual([
			{ bulletStyle: 1, bulletText: '', indentLeft: 22.5, indentFirst: -22.5 },
			{ bulletStyle: 0, indentLeft: 22.5, indentFirst: -22.5 },
			{ bulletStyle: 0, indentLeft: 22.5, indentFirst: -22.5 },
		]);
	});

	it('leaves the paragraph alone that the text only goes into', () => {
		const html = '<p align="right">one</p><p align="right">two</p>';
		expect(paragraphs(html)).toHaveLength(2);
		expect(paragraphs(html, { first: false, last: true })).toHaveLength(1);
		expect(paragraphs('<p align="right">one</p>', { first: true, last: false })).toEqual([]);
	});

	it('takes nothing from markup that no drawing can store', () => {
		const html =
			'<script>bad()</script><style>p{}</style><p onclick="bad()" style="font-size:99999pt;' +
			'color:url(//example.com)">a\ud800b\u0001<img src="x" onerror="bad()"></p>';
		const { text, spans } = readVisioTextHtml(html, ALONE)!;
		expect(text).toBe('ab');
		expect(spans[0]).toEqual({ start: 0, end: 2, patch: plain });
		expect(readVisioTextHtml('<script>bad()</script>', ALONE)).toBeUndefined();
		// More than is read of it: the plain text is pasted instead.
		const deep = '<b>'.repeat(50_001) + 'x'.repeat(200_000);
		expect(readVisioTextHtml(deep, ALONE)).toBeUndefined();
	});

	it('leaves the bullet of a line alone that a part of a paragraph goes to', () => {
		const place = { ...ALONE, bullet: true };
		expect(paragraphs('<span style="color:#000000">beta</span>', place)).toEqual([]);
		// A paragraph of its own is in no list: the bullet goes, and the room for it.
		expect(paragraphs('<p>beta</p>', place)).toEqual([
			{ bulletStyle: 0, indentLeft: 0, indentFirst: 0 },
		]);
	});

	it('keeps lines and tabs that are characters', () => {
		const code = 'if (a) {\n\treturn 1;\n}';
		const html = `<span style="white-space: pre-wrap">${code}</span>`;
		expect(readVisioTextHtml(html, ALONE)!.text).toBe(code);
		const copied = visioTextHtml(visioDraftShape(EMPTY, TYPED, 'Name\tValue'), 0, 10);
		const elsewhere = copied.replace(/ data-office-copy="[^"]*"/, '');
		expect(readVisioTextHtml(elsewhere, ALONE)!.text).toBe('Name\tValue');
	});

	it('copies text typed in a shape that has none stored', () => {
		const shape = visioDraftShape(EMPTY, TYPED, 'one\ntwo');
		const html = visioTextHtml(shape, 0, 7);
		expect(html).toContain('>one</span></p>');
		const { text, spans } = readVisioTextHtml(html, ALONE)!;
		expect(text).toBe('one\ntwo');
		expect(spans.filter((span) => span.paragraph)).toHaveLength(2);
		// A copy without text leaves the paste to the plain text of the clipboard.
		expect(readVisioTextHtml(visioTextHtml(EMPTY, 0, 0), ALONE)).toBeUndefined();
	});

	it('copies only what a format command takes', async () => {
		const body = cell('Width', 4) + cell('Height', 2) + rectangle;
		const rows =
			'<Section N="Paragraph"><Row IX="0"><Cell N="Bullet" V="1"/><Cell N="BulletStr" V="-&gt;"/>' +
			'<Cell N="IndLeft" V="-0.5"/><Cell N="SpBefore" V="0.1"/></Row></Section>';
		const bold = '<Section N="Character"><Row IX="0"><Cell N="Style" V="1"/></Row></Section>';
		const shapes = [
			shapeXml('1', `${body}${bold}${rows}<Text>from</Text>`),
			shapeXml('2', `${body}<Text>to</Text>`),
		];
		const source = await fixture({
			pages: [{ id: '0', contents: `<Shapes>${shapes.join('')}</Shapes>` }],
		});
		const page = (await parseVsdx(source)).pages[0]!;
		const html = visioTextHtml(visioTextShape(page, '1')!, 0, 4);
		const { spans } = readVisioTextHtml(html, ALONE)!;
		const format = spans.find((span) => span.paragraph)!.paragraph!;
		expect(format).toMatchObject({ bulletStyle: 1, bulletText: '', spaceBefore: 7.2 });
		expect(format).not.toHaveProperty('indentLeft');
		const to = visioDraftShape(visioTextShape(page, '2')!, TYPED, 'from');
		const target = { pageId: '0', shapeId: '2' };
		const { bytes } = await editVsdx(source, [
			{ type: 'replace-plain-text', ...target, text: 'from' },
			...visioFormatChanges(to, spans).map(({ start, end, patch }) => ({
				type: 'format-text' as const,
				...target,
				...patch,
				range: visioFormatRange(to, start, end),
			})),
		]);
		const { text } = visioTextShape((await parseVsdx(bytes)).pages[0]!, '2')!;
		expect([text.runs[0]!.bold, text.paragraphs![0]!.bullet?.text]).toEqual([true, '•']);
	});

	it('stores a paste as few commands, and copies the text with its formats', async () => {
		const body = cell('Width', 4) + cell('Height', 2) + rectangle + '<Text>x</Text>';
		const source = await fixture({
			document: '<FaceNames><FaceName ID="0" Name="Arial"/></FaceNames>',
			pages: [{ id: '0', contents: `<Shapes>${shapeXml('1', body)}</Shapes>` }],
		});
		const read = async (bytes: Uint8Array) =>
			visioTextShape((await parseVsdx(bytes)).pages[0]!, '1')!;
		const edit = async (bytes: Uint8Array, edits: VisioEdit[]) =>
			(await editVsdx(bytes, edits)).bytes;
		const target = { pageId: '0', shapeId: '1' };
		const pasted = readVisioTextHtml(
			'<p><b>Head</b></p><ul><li>one <i>two</i></li><li>three</li></ul>',
			ALONE,
		)!;
		const typed = await edit(source, [
			{ type: 'replace-plain-text', ...target, text: pasted.text },
		]);
		const draft = await read(typed);
		const changes = visioFormatChanges(draft, pasted.spans);
		expect(changes).toHaveLength(3);
		const saved = await edit(
			typed,
			changes.map(({ start, end, patch }) => ({
				type: 'format-text' as const,
				...target,
				...patch,
				range: visioFormatRange(draft, start, end),
			})),
		);
		const shape = await read(saved);
		expect(shape.text.runs.filter((run) => run.bold).map((run) => run.text.trim())).toEqual([
			'Head',
		]);
		expect(shape.text.paragraphs!.map((item) => item.bullet?.text)).toEqual([undefined, '•', '•']);
		// What is copied here comes back as it was, and without markup of its own in other apps.
		const html = visioTextHtml(shape, 0, shape.text.plainText.length);
		expect(html).toContain('<ul><li');
		expect(html).toContain('font-weight:bold');
		const again = readVisioTextHtml(html, ALONE)!;
		expect(again.text).toBe(shape.text.plainText);
		expect(visioFormatChanges(shape, again.spans)).toEqual([]);
		const elsewhere = readVisioTextHtml(html.replace(/ data-office-copy="[^"]*"/, ''), ALONE)!;
		expect(elsewhere.text).toBe(shape.text.plainText);
		expect(elsewhere.spans.some(({ patch }) => patch.bold)).toBe(true);
	});

	it('writes the characters of a drawing as text', () => {
		const shape = {
			text: {
				plainText: '<img src=x>',
				margins: { left: 0, right: 0, top: 0, bottom: 0 },
				runs: [
					{
						text: '<img src=x>',
						bold: false,
						italic: false,
						underline: false,
						fontFamily: "x';}</style><script>",
						fontSize: 1 / 6,
						color: '#000000',
					},
				],
				paragraphs: [{ start: 0, end: 11, horizontalAlign: 'left', lineSpacing: {} }],
			},
		};
		const html = visioTextHtml(shape as never, 0, 11);
		expect(html).toContain('&lt;img src=x&gt;');
		expect(html).not.toMatch(/<(img|script)/);
		expect(html).not.toContain('</style>');
	});
});
