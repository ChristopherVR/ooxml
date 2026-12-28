import { describe, expect, it, vi } from 'vitest';
import { editVsdx, type VisioTextFormatEdit } from './edit';
import { parseVsdx } from './parser';
import { parseXml } from '../xml';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';
import { visioTextDraftEdit } from './ui/text-draft';
import {
	visioDraftShape,
	visioFormatRange,
	visioTextRangeDialogValues,
	visioTextRangeEdits,
	visioTextRangeShape,
} from './ui/text-range-format';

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

	it('takes few parts of a text with many formats out of the drawing', async () => {
		const count = 400;
		const row = (index: number) =>
			`<Row IX="${index}">${cell('Style', index % 2)}${cell('Size', 0.1)}</Row>`;
		const rows = section('Character', Array.from({ length: count }, (_, i) => row(i)).join(''));
		const text = Array.from({ length: count }, (_, i) => `<cp IX="${i}"/>ab`).join('');
		let bytes = await drawing(`${rows}<Text>${text}</Text>`);
		// Each one makes the DOM list the children of its parent again.
		const node = Object.getPrototypeOf(
			Object.getPrototypeOf(parseXml('<a/>').documentElement),
		) as Node;
		const spies = (['removeChild', 'insertBefore', 'replaceChild'] as const).map((name) =>
			vi.spyOn(node, name),
		);
		try {
			for (const start of [101, 301]) bytes = await format(bytes, start, start + 2, { bold: true });
			expect(spies[0]!.mock.calls.length + spies[2]!.mock.calls.length).toBeLessThan(count / 4);
			expect(
				spies[1]!.mock.calls.filter(([, before]) => before && before.parentNode).length,
			).toBeLessThan(count / 4);
		} finally {
			for (const spy of spies) spy.mockRestore();
		}
		const shown = await runs(bytes);
		expect(shown).toHaveLength(count + 4);
		expect(shown.slice(50, 53)).toEqual([
			['a', false, false],
			['b', true, false],
			['a', true, false],
		]);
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

	const stops = async (bytes: Uint8Array) =>
		(await read(bytes)).text.paragraphs!.map((item) =>
			(item.tabs ?? []).filter((stop) => stop.position).map((stop) => [stop.position, stop.align]),
		);
	const oneTab = (position: number, align: 'left' | 'center' | 'right') => ({
		tabStops: [{ position: position * 72, align }],
	});

	it('gives the paragraphs of a selection line spacing and tab stops of their own', async () => {
		const row = `<Row IX="0">${cell('Position0', 0.5)}${cell('Alignment0', 0)}${cell('Position1', 0)}${cell('Alignment1', 0)}</Row>`;
		const bytes = await drawing(`${section('Tabs', row)}<Text>one\ntwo\nthree</Text>`);
		const lineSpacing = { kind: 'multiple', value: 2 } as const;
		const saved = await format(bytes, 5, 5, { ...oneTab(1, 'center'), lineSpacing });
		expect(await stops(saved)).toEqual([[[0.5, 'left']], [[1, 'center']], [[0.5, 'left']]]);
		expect(
			(await read(saved)).text.paragraphs!.map((item) => item.lineSpacing.value === 2),
		).toEqual([false, true, false]);
		const more = await format(saved, 5, 9, oneTab(2, 'right'));
		expect(await stops(more)).toEqual([[[0.5, 'left']], [[2, 'right']], [[2, 'right']]]);
		expect(await format(more, 5, 9, oneTab(2, 'right'))).toEqual(more);
	});

	it('writes every tab stop row when the whole text gets the stops', async () => {
		const saved = await format(await drawing('<Text>one\ntwo</Text>'), 4, 4, oneTab(1, 'center'));
		const whole = { type: 'format-text', pageId: '0', shapeId: '1', ...oneTab(3, 'left') } as const;
		expect(await stops((await editVsdx(saved, [whole])).bytes)).toEqual([
			[[3, 'left']],
			[[3, 'left']],
		]);
	});

	it('keeps the tab stops of a paragraph while its text is typed on', async () => {
		const saved = await format(await drawing('<Text>one\ntwo</Text>'), 4, 4, oneTab(1, 'center'));
		const page = (await parseVsdx(saved)).pages[0]!;
		const typed = visioTextDraftEdit(page, '1', 'one\ntwos', { ranges: true })!;
		const bytes = (await editVsdx(saved, [typed])).bytes;
		expect((await read(bytes)).text.plainText).toBe('one\ntwos');
		expect(await stops(bytes)).toEqual([[], [[1, 'center']]]);
	});

	it('gives part of a stencil shape its own tab stops', async () => {
		const bytes = await fixture({
			document: fonts,
			masters: [{ id: '4', shapes: shape('9', body('<Text>one\ntwo</Text>')) }],
			pages: [{ id: '0', contents: `<Shapes>${shape('1', '', 'Master="4"')}</Shapes>` }],
		});
		expect(await stops(await format(bytes, 4, 7, oneTab(1, 'right')))).toEqual([
			[],
			[[1, 'right']],
		]);
	});

	it('sends the changes of the Text dialog to the characters, the paragraphs or the shape', async () => {
		const model = await read(await drawing('<Text>one\ntwo</Text>'));
		const patch = { bold: true, spaceAfter: 6, verticalAlign: 'top' } as const;
		const target = { type: 'format-text', pageId: '0', shapeId: '1' };
		expect(visioTextRangeEdits('0', model, 4, 7, patch)).toEqual([
			{ ...target, ...patch, range: { start: 4, end: 7, expectedText: 'one\ntwo' } },
		]);
		// Nothing is selected at an insertion point, so the characters are all of the shape's.
		expect(visioTextRangeEdits('0', model, 5, 5, patch)).toEqual([
			{ ...target, bold: true },
			{
				...target,
				spaceAfter: 6,
				verticalAlign: 'top',
				range: { start: 5, end: 5, expectedText: 'one\ntwo' },
			},
		]);
	});

	it('shows the Text dialog values of the selected text', async () => {
		const bold = await format(await drawing('<Text>one\ntwo</Text>'), 4, 7, {
			bold: true,
			spaceAfter: 6,
		});
		const model = await read(bold);
		expect(visioTextRangeDialogValues(model, 4, 7)).toMatchObject({ bold: true, spaceAfter: 6 });
		expect(visioTextRangeDialogValues(model, 0, 3)).toMatchObject({ bold: false, spaceAfter: 0 });
		expect(visioTextRangeDialogValues(model, 5, 5)).toMatchObject({ bold: false, spaceAfter: 6 });
	});

	it('reads the state of the selected runs and paragraphs only', async () => {
		const bytes = await format(await drawing('<Text>one\ntwo</Text>'), 0, 3, { bold: true });
		const model = await read(bytes);
		expect(visioTextRangeShape(model, 0, 3).text.runs.every((run) => run.bold)).toBe(true);
		expect(visioTextRangeShape(model, 4, 7).text.runs.some((run) => run.bold)).toBe(false);
		expect(visioTextRangeShape(model, 4, 7).text.paragraphs).toHaveLength(1);
	});
});
