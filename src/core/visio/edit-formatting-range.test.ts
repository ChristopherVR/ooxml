import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioTextFormatEdit } from './edit';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';
import { visioTextDraftEdit } from './ui/text-draft';
import { visioDraftShape, visioFormatRange, visioTextRangeShape } from './ui/text-range-format';

const fonts = '<FaceNames><FaceName ID="0" Name="Arial"/></FaceNames>';
const body = (extra: string) => cell('Width', 4) + cell('Height', 2) + rectangle + extra;
const drawing = (extra: string) =>
	fixture({
		document: fonts,
		pages: [{ id: '0', contents: `<Shapes>${shape('1', body(extra))}</Shapes>` }],
	});
const read = async (bytes: Uint8Array) => (await parseVsdx(bytes)).pages[0]!.shapes[0]!;
const format = async (
	bytes: Uint8Array,
	start: number,
	end: number,
	patch: Partial<VisioTextFormatEdit>,
) => {
	const range = visioFormatRange(await read(bytes), start, end);
	const edit = { type: 'format-text', pageId: '0', shapeId: '1', ...patch, range } as const;
	return (await editVsdx(bytes, [edit])).bytes;
};
const runs = async (bytes: Uint8Array) =>
	(await read(bytes)).text.runs.map((run) => [run.text, run.bold, run.italic]);

describe('formatting part of a text', () => {
	it('formats the selected characters and leaves the text around them', async () => {
		const saved = await format(await drawing('<Text>Hello world</Text>'), 6, 11, { bold: true });
		expect((await read(saved)).text.plainText).toBe('Hello world');
		expect(await runs(saved)).toEqual([
			['Hello ', false, false],
			['world', true, false],
		]);
		expect(await runs(await format(saved, 2, 8, { italic: true }))).toEqual([
			['He', false, false],
			['llo ', false, true],
			['wo', true, true],
			['rld', true, false],
		]);
	});

	it('formats part of a text in the transaction that types it', async () => {
		const rows = section('Character', `<Row IX="1">${cell('Style', 2)}</Row>`);
		const bytes = await drawing(`${rows}<Text>one <cp IX="1"/>two</Text>`);
		const page = (await parseVsdx(bytes)).pages[0]!;
		const draft = 'one twenty two';
		const typed = visioTextDraftEdit(page, '1', draft, { ranges: true })!;
		const shape = visioDraftShape(page.shapes[0]!, typed, draft);
		const format = {
			type: 'format-text',
			pageId: '0',
			shapeId: '1',
			bold: true,
			range: visioFormatRange(shape, 11, 14),
		} as const;
		const saved = (await editVsdx(bytes, [typed, format])).bytes;
		expect(shape.text.runs.map((run) => run.text)).toEqual(
			(await read((await editVsdx(bytes, [typed])).bytes)).text.runs.map((run) => run.text),
		);
		expect((await runs(saved)).at(-1)).toEqual(['two', true, true]);
		expect((await read(saved)).text.plainText).toBe(draft);
	});

	it('keeps the row that a later run uses', async () => {
		const rows = section(
			'Character',
			`<Row IX="0">${cell('Style', 0)}</Row><Row IX="1">${cell('Style', 2)}</Row>`,
		);
		const bytes = await drawing(`${rows}<Text>ab<cp IX="1"/>cdef</Text>`);
		expect(await runs(await format(bytes, 1, 4, { bold: true }))).toEqual([
			['a', false, false],
			['b', true, false],
			['cd', true, true],
			['ef', false, true],
		]);
	});

	it('formats part of the text a stencil shape inherits', async () => {
		const bytes = await fixture({
			document: fonts,
			masters: [{ id: '4', shapes: shape('9', body('<Text>Hello world</Text>')) }],
			pages: [{ id: '0', contents: `<Shapes>${shape('1', '', 'Master="4"')}</Shapes>` }],
		});
		expect(await runs(await format(bytes, 0, 5, { bold: true }))).toEqual([
			['Hello', true, false],
			[' world', false, false],
		]);
	});

	it('aligns the paragraphs that a selection or the insertion point is in', async () => {
		const bytes = await drawing('<Text>one\ntwo\nthree</Text>');
		const align = async (start: number, end: number) =>
			(
				await read(await format(bytes, start, end, { horizontalAlign: 'right' }))
			).text.paragraphs!.map((item) => item.horizontalAlign === 'right');
		expect(await align(5, 5)).toEqual([false, true, false]);
		expect(await align(2, 5)).toEqual([true, true, false]);
		expect(await align(0, 4)).toEqual([true, false, false]);
	});

	it('changes nothing when the text already has the formatting', async () => {
		const bytes = await format(await drawing('<Text>Hello world</Text>'), 0, 5, { bold: true });
		expect(await format(bytes, 0, 5, { bold: true })).toEqual(bytes);
	});

	it('takes a text field whole', async () => {
		const field = section('Field', `<Row IX="0">${cell('Value', 1234)}</Row>`);
		// Shown as `W 1234 in`; the offsets saved are those of the text in the file.
		const bytes = await drawing(`${field}<Text>W <fld IX="0">4.00</fld> in</Text>`);
		expect(visioFormatRange(await read(bytes), 3, 4)).toMatchObject({ start: 2, end: 6 });
	});

	it.each([
		[{ start: 0, end: 2, expectedText: 'Other' }, 'EDIT_STALE_TEXT'],
		[{ start: 0, end: 9, expectedText: 'Hello' }, 'INVALID_EDIT'],
		[{ start: 3, end: 1, expectedText: 'Hello' }, 'INVALID_EDIT'],
		[{ start: 2, end: 2, expectedText: 'Hello' }, 'UNSUPPORTED_TEXT_RANGE'],
	])('refuses the range %j', async (range, code) => {
		const edit = { type: 'format-text', pageId: '0', shapeId: '1', bold: true, range } as const;
		await expect(editVsdx(await drawing('<Text>Hello</Text>'), [edit])).rejects.toMatchObject({
			code,
		});
	});

	it('reads the state of the selected runs and paragraphs only', async () => {
		const bytes = await format(await drawing('<Text>one\ntwo</Text>'), 0, 3, { bold: true });
		const model = await read(bytes);
		expect(visioTextRangeShape(model, 0, 3).text.runs.every((run) => run.bold)).toBe(true);
		expect(visioTextRangeShape(model, 4, 7).text.runs.some((run) => run.bold)).toBe(false);
		expect(visioTextRangeShape(model, 4, 7).text.paragraphs).toHaveLength(1);
	});
});
