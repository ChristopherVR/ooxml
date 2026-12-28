import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import evidence from './__fixtures__/partial-formats-native.json';
import { editVsdx, type VisioEdit } from './edit';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, section, shape, textRow } from './test-fixtures';
import type { VisioShape } from './model';
import { visioTextDraftEdit } from './ui/text-draft';
import { visioFormatRange } from './ui/text-range-format';

const fixtureBytes = async (name: string) =>
	new Uint8Array(await readFile(join(import.meta.dirname, '__fixtures__', name)));
const PAGE = 'visio/pages/page1.xml';
const shapesOf = async (bytes: Uint8Array) =>
	new Map((await parseVsdx(bytes)).pages[0]!.shapes.map((item) => [item.id, item]));
const color = (value: string) =>
	`RGB(${[1, 3, 5].map((at) => parseInt(value.slice(at, at + 2), 16)).join(', ')})`;
const ALIGN = { left: 0, center: 1, right: 2, justify: 3 } as const;

/** Equal formats as Visio reads them: length, style bits, points, colour and alignment. */
function formats({ text }: VisioShape): (number | string)[][] {
	const result: (number | string)[][] = [];
	for (let at = 0; at < text.plainText.length; at++) {
		let end = 0;
		const run = text.runs.find((item) => (end += item.text.length) > at)!;
		const paragraph = text.paragraphs!.find((item) => at <= item.end)!;
		const format = [
			(run.bold ? 1 : 0) + (run.italic ? 2 : 0) + (run.underline ? 4 : 0),
			Math.round(run.fontSize * 7200) / 100,
			color(run.color),
			ALIGN[paragraph.horizontalAlign as keyof typeof ALIGN],
		];
		const last = result.at(-1);
		if (last && String(last.slice(1)) === String(format)) last[0] = Number(last[0]) + 1;
		else result.push([1, ...format]);
	}
	return result;
}
type Edit = {
	c?: number[];
	p?: number[];
	t?: string;
	bold?: boolean;
	italic?: boolean;
	size?: number;
	align?: number;
};

describe('formats of a part of a text (Visio 16)', () => {
	it('reads what Visio saved after formatting parts', async () => {
		const shapes = await shapesOf(await fixtureBytes('partial-formats-native.vsdx'));
		for (const { name, shape: id, native } of evidence.cases)
			expect({
				name,
				text: shapes.get(id)!.text.plainText,
				runs: formats(shapes.get(id)!),
			}).toEqual({ name, ...native });
	});

	it('formats the same parts and saves rows that Visio reads alike', async () => {
		let bytes: Uint8Array = await fixtureBytes('partial-formats-original.vsdx');
		for (const { shape: shapeId, edits } of evidence.cases)
			for (const edit of edits as Edit[]) {
				const page = (await parseVsdx(bytes)).pages[0]!;
				const target = page.shapes.find((item) => item.id === shapeId)!;
				const [start, end] = (edit.c ?? edit.p ?? []) as [number, number];
				const command: VisioEdit =
					edit.t === undefined
						? {
								type: 'format-text',
								pageId: page.id,
								shapeId,
								range: visioFormatRange(target, start, end)!,
								...(edit.bold ? { bold: true } : {}),
								...(edit.italic ? { italic: true } : {}),
								...(edit.size ? { fontSize: edit.size } : {}),
								...(edit.p ? { horizontalAlign: edit.align === 2 ? 'right' : 'center' } : {}),
							}
						: visioTextDraftEdit(page, shapeId, edit.t, { ranges: true })!;
				bytes = (await editVsdx(bytes, [command])).bytes;
			}
		const shapes = await shapesOf(bytes);
		for (const { name, shape: id, native } of evidence.cases)
			expect({
				name,
				text: shapes.get(id)!.text.plainText,
				runs: formats(shapes.get(id)!),
			}).toEqual({ name, ...native });
		// Visio takes nothing of row zero for a later row, so each has every cell or a row to inherit.
		const root = await (await VisioPackage.open(bytes)).readXml(PAGE);
		let whole = 0;
		for (const item of Array.from(root.getElementsByTagName('Shape'))) {
			const markers = Array.from(item.getElementsByTagName('cp')).map((node) =>
				Number(node.getAttribute('IX')),
			);
			expect(markers).toEqual(markers.map((_, index) => index));
			if (item.hasAttribute('Master')) continue;
			for (const row of Array.from(item.getElementsByTagName('Row'))) {
				const name = (row.parentNode as Element).getAttribute('N');
				const names = Array.from(row.getElementsByTagName('Cell')).map((node) =>
					node.getAttribute('N'),
				);
				if (row.getAttribute('IX') === '0' || (name !== 'Character' && name !== 'Paragraph'))
					continue;
				whole++;
				expect(names).toEqual(
					expect.arrayContaining(
						name === 'Character' ? ['Font', 'Color', 'FontScale', 'Size'] : ['SpLine', 'HorzAlign'],
					),
				);
			}
		}
		expect(whole).toBeGreaterThan(5);
	});

	it('shows files with other rows and markers as Visio paints them', async () => {
		const shapes = await shapesOf(await fixtureBytes('partial-formats-other.vsdx'));
		const seen = evidence.others.map(({ name, shape: id }) => [
			name,
			formats(shapes.get(id)!).map(([length, style, size, ink]) =>
				[length, style, size, ink === 'RGB(200, 0, 0)' ? 'red' : ink].join(' '),
			),
		]);
		// Read off partial-formats-other.png.
		expect(Object.fromEntries(seen)).toEqual({
			'own: later row with a style only': ['4 0 11 red', '4 1 12 RGB(0, 0, 0)'],
			'own: later row first': ['7 0 11 red', '1 1 11 red'],
			'own: later row first, with a style only': ['7 0 11 red', '1 1 12 RGB(0, 0, 0)'],
			'own: a row used twice': ['4 0 11 red', '4 1 11 red'],
			'own: a number left out': ['3 0 11 red', '5 2 11 RGB(0, 0, 200)'],
			'own: only a later row': ['4 1 11 red', '4 2 11 RGB(0, 0, 200)'],
			'own: paragraphs in reverse': ['10 0 11 red'],
			'rich: no markers over formats': [
				'2 0 11 red',
				'2 2 11 red',
				'3 0 11 red',
				'2 4 18 red',
				'5 0 11 red',
			],
		});
		expect(shapes.get('19')!.text.paragraphs!.map((item) => item.horizontalAlign)).toEqual([
			'left',
			'left',
		]);
	});

	it('says that Visio piles up the letters of a row without a scale', async () => {
		const document = await parseVsdx(await fixtureBytes('partial-formats-other.vsdx'));
		const notices = document.diagnostics.filter((item) => item.code === 'incomplete-text-format');
		expect(new Set(notices.map((item) => item.shapeId))).toEqual(new Set(['9', '15']));
	});

	const drawing = (rows: string, text: string) =>
		fixture({
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape(
						'1',
						cell('Width', 4) + cell('Height', 2) + rectangle + rows + `<Text>${text}</Text>`,
					)}</Shapes>`,
				},
			],
		});
	const three = section(
		'Character',
		`<Row IX="0">${cell('Style', 0)}</Row>${textRow('Character', 1, { Style: 1 })}${textRow('Character', 2, { Style: 2 })}`,
	);
	const bold = (shapeId: string, start: number, end: number, expectedText: string): VisioEdit => ({
		type: 'format-text',
		pageId: '0',
		shapeId,
		bold: true,
		range: { start, end, expectedText },
	});

	it('refuses to move a row that a formula names by its number', async () => {
		const user = section('User', `<Row N="Double">${cell('Value', 1, 'Char.Size[3]*2')}</Row>`);
		const bytes = await drawing(three + user, '<cp IX="0"/>ab<cp IX="1"/>cd<cp IX="2"/>ef');
		// Without the letters of the second run, the third run becomes row 1.
		const cut: VisioEdit = {
			type: 'replace-text-ranges',
			pageId: '0',
			shapeId: '1',
			expectedText: 'abcdef',
			ranges: [{ start: 2, end: 4, text: '' }],
		};
		await expect(editVsdx(bytes, [cut])).rejects.toMatchObject({
			code: expect.stringMatching(/^EDIT_\w+_DEPENDENCY$/),
		});
		const free = await editVsdx(
			await drawing(three, '<cp IX="0"/>ab<cp IX="1"/>cd<cp IX="2"/>ef'),
			[cut],
		);
		const { text } = (await shapesOf(free.bytes)).get('1')!;
		expect(text.runs.map((run) => [run.text, run.bold, run.italic])).toEqual([
			['ab', false, false],
			['ef', false, true],
		]);
	});

	it.each([
		['One format', '4', ['3', '4', '7', '9']],
		['Several formats', '2', ['10', '11', '12', '13']],
	])(
		'keeps the formats of a shape of "%s" under the other master',
		async (_name, masterId, ids) => {
			// The rows hold what differs from the old master. Visio's own ReplaceShape keeps only that, and
			// piles the letters up under a master without such rows.
			const bytes = await fixtureBytes('partial-formats-native.vsdx');
			const before = await shapesOf(bytes);
			const saved = await editVsdx(
				bytes,
				ids.map((shapeId) => ({ type: 'change-shape' as const, pageId: '0', shapeId, masterId })),
			);
			const after = await shapesOf(saved.bytes);
			for (const id of ids) expect(formats(after.get(id)!)).toEqual(formats(before.get(id)!));
		},
	);

	it('works through many runs and markers of a small file in time', async () => {
		const runs = 4000;
		const rows = Array.from({ length: runs }, (_, index) => `<Row IX="${index}"/>`).join('');
		const text = Array.from({ length: runs }, (_, index) => `<cp IX="${runs - 1 - index}"/>x`);
		const bytes = await drawing(section('Character', rows), text.join(''));
		const started = performance.now();
		const parsed = await parseVsdx(bytes);
		expect(parsed.pages[0]!.shapes[0]!.text.plainText).toHaveLength(runs);
		await editVsdx(bytes, [bold('1', 0, 2, 'x'.repeat(runs))]).catch((error: unknown) => {
			expect(error).toMatchObject({ code: expect.stringMatching(/^(EDIT_|LIMIT_)/) });
		});
		expect(performance.now() - started).toBeLessThan(15_000);
	});
});
