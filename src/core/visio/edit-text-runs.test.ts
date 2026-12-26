import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { editVsdx } from './edit';
import type { VisioShape } from './model';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';
import { visioTextDraftEdit } from './ui/text-draft';
import { visioDraftShape } from './ui/text-range-format';

const TEXT = 'abCD\nEFgh\nij\nkL';
/**
 * What Visio 16.0 leaves when the characters from the first offset to the second are replaced
 * (`scripts/office/visio/record-visio-text-runs.ps1`): the style of every character (bold, italic,
 * underlined, small caps) and the alignment of every paragraph.
 */
const RECORDED: readonly [number, number, string, string, string][] = [
	[2, 4, '', '..buu..b....s', 'lrrc'],
	[1, 4, 'XYZ', '....buu..b....s', 'lrrc'],
	[1, 1, '\n', '...iibuu..b....s', 'llrrc'],
	[4, 5, '', '..iiuu..b....s', 'lrc'],
	[3, 6, 'Q', '..iiu..b....s', 'lrc'],
	[0, 4, '', 'buu..b....s', 'lrrc'],
	[0, 15, 'New', '...', 'l'],
	[5, 9, '', '..iibb....s', 'lrrc'],
	[0, 10, 'Z', '.....s', 'lc'],
	[2, 2, 'X', '...iibuu..b....s', 'lrrc'],
	[4, 4, '\nNew', '..iiibbbbuu..b....s', 'llrrc'],
	[5, 5, 'N', '..iibuuu..b....s', 'lrrc'],
	[5, 5, 'N\n', '..iibuuuu..b....s', 'lrrrc'],
	[9, 10, '', '..iibuu......s', 'lrc'],
	[15, 15, '\nlast', '..iibuu..b....ss....', 'lrrcc'],
	[0, 15, '', '', ''],
	[4, 5, ' ', '..iibuu..b....s', 'lrc'],
	[2, 9, 'one\ntwo\nthree', '..iiiibbbbbbbbbb....s', 'lllrc'],
	[2, 7, 'one\ntwo', '..iiii.....b....s', 'llrc'],
	[14, 15, '', '..iibuu..b....', 'lrrc'],
	[14, 15, 'M', '..iibuu..b....s', 'lrrc'],
	[13, 15, 'M', '..iibuu..b....', 'lrrc'],
	[9, 15, '', '..iibuu..', 'lr'],
	[9, 13, '\n', '..iibuu..b.s', 'lrr'],
	[10, 13, '', '..iibuu..b.s', 'lrc'],
	[5, 10, '', '..iib....s', 'lrc'],
	[4, 9, '', '..iib....s', 'lrc'],
	[0, 5, '', 'uu..b....s', 'rrc'],
];

const row = (index: number, name: string, value: number) =>
	`<Row IX="${index}">${cell(name, value)}</Row>`;
const BODY =
	cell('Width', 2) +
	cell('Height', 1) +
	rectangle +
	section(
		'Character',
		[0, 2, 1, 4, 0, 1, 0, 8, 0].map((value, index) => row(index, 'Style', value)).join(''),
	) +
	section('Paragraph', [0, 2, 1].map((value, index) => row(index, 'HorzAlign', value)).join('')) +
	'<Text><cp IX="0"/><pp IX="0"/><tp IX="0"/>ab<cp IX="1"/>CD<cp IX="2"/>\n' +
	'<cp IX="3"/><pp IX="1"/>EF<cp IX="4"/>gh<cp IX="5"/>\n<cp IX="6"/>ij\n' +
	'<pp IX="2"/>k<cp IX="7"/>L<cp IX="8"/>\n</Text>';
const drawing = (kind: string) =>
	fixture(
		kind === 'local'
			? { pages: [{ id: '0', contents: `<Shapes>${shape('1', BODY)}</Shapes>` }] }
			: {
					masters: [{ id: '4', shapes: shape('9', BODY) }],
					pages: [{ id: '0', contents: `<Shapes>${shape('1', '', 'Master="4"')}</Shapes>` }],
				},
	);
const formats = ({ text }: VisioShape) => [
	text.plainText,
	text.runs
		.map((run) =>
			(run.bold ? 'b' : run.italic ? 'i' : run.underline ? 'u' : run.textCase ? 's' : '.').repeat(
				run.text.length,
			),
		)
		.join(''),
	(text.paragraphs ?? []).map((item) => item.horizontalAlign[0]).join(''),
];
/** Range commands replace at least one character, so an insertion takes one beside it along. */
const replacement = (text: string, start: number, end: number, typed: string) =>
	start !== end
		? { start, end, text: typed }
		: start > 0 && text[start - 1] !== '\n'
			? { start: start - 1, end, text: text[start - 1] + typed }
			: { start, end: end + 1, text: typed + text[end] };
const page = async (bytes: Uint8Array) => (await parseVsdx(bytes)).pages[0]!;

describe.each(['local', 'instance'])('typing over part of a formatted %s text', (kind) => {
	it.each(RECORDED)('replaces %i-%i with %j as Visio does', async (start, end, text, ...styles) => {
		const bytes = await drawing(kind);
		const range = replacement(TEXT, start, end, text);
		const saved = await editVsdx(bytes, [
			{
				type: 'replace-text-ranges',
				pageId: '0',
				shapeId: '1',
				expectedText: TEXT,
				ranges: [range],
			},
		]);
		const expected = [TEXT.slice(0, start) + text + TEXT.slice(end), ...styles];
		expect(formats((await page(saved.bytes)).shapes[0]!)).toEqual(expected);
	});

	it('shows the draft as the edit made from it is saved', async () => {
		const bytes = await drawing(kind);
		const source = await page(bytes);
		for (const [start, end, text] of RECORDED) {
			const draft = TEXT.slice(0, start) + text + TEXT.slice(end);
			const edit = visioTextDraftEdit(source, '1', draft, { ranges: true })!;
			const saved = await page((await editVsdx(bytes, [edit])).bytes);
			if (draft)
				expect(formats(visioDraftShape(source.shapes[0]!, edit, draft)), draft).toEqual(
					formats(saved.shapes[0]!),
				);
			else expect(saved.shapes[0]!.text.plainText).toBe('');
		}
	});
});

it('keeps the paragraph marker of an empty last paragraph that is typed in', async () => {
	const bytes = await fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', `${BODY.replace(/<Text>[^]*/, '')}<Text><cp IX="0"/>a\n<pp IX="1"/>\n</Text>`)}</Shapes>`,
			},
		],
	});
	const edit = visioTextDraftEdit(await page(bytes), '1', 'a\nb', { ranges: true })!;
	const saved = await page((await editVsdx(bytes, [edit])).bytes);
	expect(formats(saved.shapes[0]!)).toEqual(['a\nb', '...', 'lr']);
});

const lines = (body: string) =>
	fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', `${BODY.replace(/<Text>[^]*/, '')}<Text>${body}\n</Text>`)}</Shapes>`,
			},
		],
	});
const drafted = async (bytes: Uint8Array, draft: string) => {
	const edit = visioTextDraftEdit(await page(bytes), '1', draft, { ranges: true })!;
	return formats((await page((await editVsdx(bytes, [edit])).bytes)).shapes[0]!);
};

it.each([
	['x\ny', 0, 'x\nyabCD\nij', '.....bb...', 'lll'],
	['1\n2\n3', 0, '1\n2\n3abCD\nij', '.......bb...', 'llll'],
	['x\ny', 5, 'abCD\nx\nyij', '..bb......', 'lll'],
])('puts %j typed at the start of a paragraph before its text', async (typed, at, ...expected) => {
	const text = 'abCD\nij';
	const bytes = await lines('<cp IX="0"/><pp IX="0"/>ab<cp IX="2"/>CD<cp IX="0"/>\nij');
	expect(await drafted(bytes, text.slice(0, at) + typed + text.slice(at))).toEqual(expected);
});

it('keeps the format of the paragraphs after two that are joined', async () => {
	const bytes = await lines('<cp IX="0"/><pp IX="0"/>a\n<pp IX="1"/>b\nc\nd');
	expect(await drafted(bytes, 'ab\nc\nd')).toEqual(['ab\nc\nd', '......', 'lrr']);
	expect(await drafted(bytes, 'Z\nc\nd')).toEqual(['Z\nc\nd', '.....', 'lrr']);
});

// Optional: the drawings that the recorder above saves.
const native = process.env.VISIO_NATIVE_TEXT_RUNS_DIR;
it.skipIf(!native)('matches the text of every recorded native edit', async () => {
	const load = async (name: string) => new Uint8Array(await readFile(join(native!, name)));
	const evidence = JSON.parse(
		new TextDecoder().decode(await load('evidence.json')).replace(/^\ufeff/, ''),
	) as {
		cases: {
			pageId: string;
			shapeId: string;
			expectedText: string;
			range: { start: number; end: number; text: string };
		}[];
	};
	const saved = await editVsdx(
		await load('original.vsdx'),
		evidence.cases.map(({ pageId, shapeId, expectedText, range }) => ({
			type: 'replace-text-ranges' as const,
			pageId,
			shapeId,
			expectedText,
			ranges: [replacement(expectedText, range.start, range.end, range.text)],
		})),
	);
	const read = async (bytes: Uint8Array) =>
		(await parseVsdx(bytes)).pages.map((item) => formats(item.shapes[0]!));
	expect(await read(saved.bytes)).toEqual(await read(await load('native.vsdx')));
});
