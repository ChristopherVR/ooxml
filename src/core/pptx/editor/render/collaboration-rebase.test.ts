import { describe, expect, it } from 'vitest';

import type { PptxSlide, TextSegment } from '../../index';
import { inventedWords, randomTexts } from '../../../test-support/random-words';
import { rebaseSlides } from './collaboration-rebase';
import { REMOTE_EDIT_DROPPED } from './collaboration-remote-values';

const shape = (id: string, extra: Record<string, unknown> = {}) => ({
	id,
	type: 'text',
	x: 0,
	y: 0,
	...extra,
});
const typed = (text: string, style: Record<string, unknown> = {}) => ({
	text,
	textSegments: [{ text, style }],
});
const slide = (id: string, elements: unknown[] = [], extra: Record<string, unknown> = {}) =>
	({ id, elements, ...extra }) as unknown as PptxSlide;
const ids = (items: readonly { id: string }[]) => items.map((item) => item.id).join('');

describe('rebaseSlides', () => {
	it('returns the room itself when nothing changed locally', () => {
		const room = [slide('a', [], { notes: 'theirs' })];
		expect(rebaseSlides([slide('a')], [slide('a')], room)).toBe(room);
	});

	it('merges fields, and keeps the local value of one both changed', () => {
		const base = [slide('a', [shape('s', { shapeStyle: { fill: 'red', line: 'red' } })])];
		const local = [
			slide('a', [shape('s', { x: 5, shapeStyle: { fill: 'blue', line: 'red' } })], {
				notes: 'me',
			}),
		];
		const room = [
			slide('a', [shape('s', { x: 9, y: 9, shapeStyle: { fill: 'red', line: 'green' } })], {
				layoutPath: 'layout2',
				comments: [{ id: 'c', text: 'theirs' }],
			}),
		];
		expect(rebaseSlides(base, local, room)).toStrictEqual([
			slide('a', [shape('s', { x: 5, y: 9, shapeStyle: { fill: 'blue', line: 'green' } })], {
				layoutPath: 'layout2',
				comments: [{ id: 'c', text: 'theirs' }],
				notes: 'me',
			}),
		]);
	});

	it('keeps comments that two people added to one slide', () => {
		const base = [slide('a', [], { comments: [{ id: '1' }] })];
		const local = [slide('a', [], { comments: [{ id: '1' }, { id: 'mine' }] })];
		const room = [slide('a', [], { comments: [{ id: '1' }, { id: 'theirs' }] })];
		const [merged] = rebaseSlides(base, local, room);
		expect(merged!.comments!.map((item) => item.id).sort()).toStrictEqual(['1', 'mine', 'theirs']);
	});

	it('keeps the first comments that two people added to one slide', () => {
		const room = [slide('a', [], { comments: [{ id: 'theirs' }] })];
		const local = [slide('a', [], { comments: [{ id: 'mine' }] })];
		expect(rebaseSlides([slide('a')], local, room)[0]!.comments).toHaveLength(2);
	});

	it('does not bring back what the room deleted, nor drop what it added', () => {
		const base = [slide('a', [shape('1'), shape('2')]), slide('b')];
		const local = [slide('a', [shape('1', { x: 3 }), shape('2')]), slide('b', [], { notes: 'x' })];
		const room = [slide('a', [shape('2'), shape('3')]), slide('c')];
		const merged = rebaseSlides(base, local, room);
		expect(ids(merged)).toBe('ac');
		expect(ids(merged[0]!.elements)).toBe('23');
	});

	it.each([
		// base, local, room, merged
		['abc', 'bca', 'abcx', 'bcax'],
		['abc', 'abc', 'cab', 'cab'],
		['abc', 'ac', 'acb', 'ac'],
		['abc', 'abnc', 'xabc', 'xabnc'],
		['abc', 'nabc', 'cab', 'ncab'],
		['abcd', 'dabc', 'abd', 'dab'],
		['ab', 'abmn', 'a', 'amn'],
	])('orders %s changed to %s here and %s in the room as %s', (base, local, room, expected) => {
		const deck = (order: string) => [...order].map((id) => slide(id));
		expect(ids(rebaseSlides(deck(base), deck(local), deck(room)))).toBe(expected);
	});

	it.each([
		['Hello world', 'Hello big world', 'Oh, Hello world', 'Oh, Hello big world'],
		['Hello world', 'Hello', 'Hello world!', 'Hello!'],
		// Not run together into one word.
		['', 'mine', 'theirs', 'theirs mine'],
		['a\u{1F600}b', 'a\u{1F601}b', 'a\u{1F600}bc', 'a\u{1F601}bc'],
	])('merges typing: %s as %s and %s', (base, local, room, expected) => {
		const deck = (text: string) => [slide('a', [shape('s', typed(text))])];
		const element = rebaseSlides(deck(base), deck(local), deck(room))[0]!.elements[0];
		expect(element).toMatchObject(typed(expected));
	});

	it('keeps formatting by one person and typing by another, and paragraph breaks', () => {
		const breakRun = { text: '\n', style: {}, isParagraphBreak: true };
		const deck = (...runs: unknown[]) => [slide('a', [shape('s', { textSegments: runs })])];
		const merged = rebaseSlides(
			deck({ text: 'one', style: {} }, breakRun, { text: 'two', style: {} }),
			deck({ text: 'one', style: { bold: true } }, breakRun, { text: 'two', style: {} }),
			deck({ text: 'one', style: {} }, breakRun, breakRun, { text: 'two!', style: {} }),
		);
		expect(merged[0]!.elements[0]).toMatchObject({
			textSegments: [
				{ text: 'one', style: { bold: true } },
				breakRun,
				breakRun,
				{ text: 'two!', style: {} },
			],
		});
	});
});

describe('rebaseSlides with long or hostile text', () => {
	const deck = (text: string) => [slide('a', [shape('s', typed(text))], {}), slide('b')];

	it.each([150_000, 400_000])('merges typing into %i characters a collaborator added', (length) => {
		const merged = rebaseSlides(deck('x'), deck('x!'), deck(`x${'q'.repeat(length)}`));
		const [run] = (merged[0]!.elements[0] as unknown as { textSegments: [{ text: string }] })
			.textSegments;
		expect(run.text).toHaveLength(length + 2);
	});

	it('takes the text of the room when it is too long to merge, and keeps the other edits', () => {
		const long = `x${'q'.repeat(3_000_000)}`;
		const local = deck('x!');
		local[1]!.notes = 'mine';
		const merged = rebaseSlides(deck('x'), local, deck(long));
		expect(merged[0]!.elements[0]).toMatchObject({ text: long });
		expect(merged[1]!.notes).toBe('mine');
	});

	it('compares two rewritten long texts in bounded time', () => {
		const text = (step: number) =>
			Array.from({ length: 80_000 }, (_, i) => 'abcdefg hij'[(i * i * step) % 11]).join('');
		const started = performance.now();
		rebaseSlides(deck(text(1)), deck(text(3)), deck(text(7)));
		expect(performance.now() - started).toBeLessThan(5000);
	});

	it('gives the slides of the room when the merge fails', () => {
		const nested = (leaf: string) => {
			let value: unknown = leaf;
			for (let depth = 0; depth < 200_000; depth++) {
				value = { value };
			}
			return value;
		};
		const deep = (leaf: string) => [slide('a', [shape('s', { metadata: nested(leaf) })])];
		const room = deep('theirs');
		expect(rebaseSlides(deep('base'), deep('mine'), room)).toBe(room);
	});
});

describe('rebaseSlides when shapes are grouped', () => {
	const group = (id: string, children: unknown[], extra: Record<string, unknown> = {}) =>
		shape(id, { type: 'group', children, ...extra });
	const base = [slide('p', [shape('a', typed('A')), shape('b', typed('B')), shape('c')])];
	const grouped = (id: string, x = 10) => [
		slide('p', [
			group(id, [shape('a', { ...typed('A'), x: -x }), shape('b', { ...typed('B'), x: -x })], {
				x,
			}),
			shape('c'),
		]),
	];
	const tree = (slides: PptxSlide[]): string => {
		const write = (items: readonly unknown[]): string =>
			(items as { id: string; text?: string; children?: unknown[] }[])
				.map(
					(item) =>
						`${item.id}${item.children ? `(${write(item.children)})` : `:${item.text ?? ''}`}`,
				)
				.join(' ');
		return write(slides[0]!.elements);
	};
	const room = (...elements: unknown[]) => [slide('p', elements)];

	it('keeps a grouping and what a collaborator typed in a grouped shape', () => {
		const theirs = room(shape('a', typed('A by them')), shape('b', typed('B')), shape('c'));
		const merged = rebaseSlides(base, grouped('g'), theirs);
		expect(tree(merged)).toBe('g(a:A by them b:B) c:');
		expect(merged[0]!.elements[0]).toMatchObject({ x: 10, children: [{ x: -10 }, { x: -10 }] });
	});

	it('keeps the structure of the room when a grouped shape was deleted, moved or grouped there', () => {
		const a = shape('a', typed('A'));
		const b = shape('b', typed('B'));
		const local = grouped('g');
		const [g] = local[0]!.elements as unknown as [{ children: Record<string, unknown>[] }];
		Object.assign(g.children[1]!, typed('B mine'));
		expect(tree(rebaseSlides(base, local, room(b, shape('c'))))).toBe('b:B mine c:');
		const moved = rebaseSlides(base, local, room({ ...a, x: 50 }, b, shape('c')));
		expect(tree(moved)).toBe('a:A b:B mine c:');
		expect(moved[0]!.elements).toMatchObject([{ x: 50 }, { x: 0 }, {}]);
		const both = rebaseSlides(base, local, grouped('h', 30));
		expect(tree(both)).toBe('h(a:A b:B mine) c:');
		expect(both[0]!.elements[0]).toMatchObject({ x: 30, children: [{ x: -30 }, { x: -30 }] });
	});

	it('applies edits to shapes a collaborator grouped, and keeps new shapes of a dropped group', () => {
		const local = [slide('p', [shape('a', { ...typed('A mine'), x: 5 }), shape('b', typed('B'))])];
		const merged = rebaseSlides(base, local, grouped('h'));
		expect(tree(merged)).toBe('h(a:A mine b:B)');
		expect(merged[0]!.elements[0]).toMatchObject({ children: [{ x: -10 }, { x: -10 }] });
		const withNew = [
			slide('p', [group('g', [shape('n', { x: 1 }), shape('a', typed('A'))], { x: 4, y: 2 })]),
		];
		const kept = rebaseSlides(base, withNew, grouped('h'))[0]!.elements;
		expect(kept.find((item) => item.id === 'n')).toMatchObject({ x: 5, y: 2 });
	});

	it('ungroups and keeps their typing, unless the group changed or was deleted meanwhile', () => {
		const typedIn = grouped('g');
		const [g] = typedIn[0]!.elements as unknown as [{ x: number; children: unknown[] }];
		g.children[0] = shape('a', { ...typed('A by them'), x: -10 });
		expect(tree(rebaseSlides(grouped('g'), base, typedIn))).toBe('a:A by them b:B c:');
		g.x = 99;
		expect(tree(rebaseSlides(grouped('g'), base, typedIn))).toBe('g(a:A by them b:B) c:');
		g.x = 10;
		g.children.push(shape('d'));
		expect(tree(rebaseSlides(grouped('g'), base, typedIn))).toBe('g(a:A by them b:B d:) c:');
		expect(tree(rebaseSlides(grouped('g'), base, room(shape('c'))))).toBe('c:');
	});
});

describe('rebaseSlides in tables and charts', () => {
	const cell = (text: string) => ({ text });
	const table = (...rows: string[]) =>
		({
			columnWidths: [...rows[0]!].map(() => 1 / rows[0]!.length),
			rows: rows.map((row) => ({ height: 20, cells: [...row].map(cell) })),
		}) as Record<string, unknown>;
	const deck = (data: Record<string, unknown>) => [slide('p', [shape('t', data)])];
	const tableOf = (slides: PptxSlide[]) => {
		const { tableData } = slides[0]!.elements[0] as unknown as {
			tableData: { columnWidths: number[]; rows: { cells: { text: string }[] }[] };
		};
		expect(tableData.rows.every((row) => row.cells.length === tableData.columnWidths.length)).toBe(
			true,
		);
		return tableData.rows.map((row) => row.cells.map((item) => item.text).join('')).join(' ');
	};
	const merge = (base: string[], local: string[], theirs: string[]) =>
		tableOf(
			rebaseSlides(
				deck({ tableData: table(...base) }),
				deck({ tableData: table(...local) }),
				deck({ tableData: table(...theirs) }),
			),
		);

	it.each([
		['different cells', ['ab', 'cd'], ['Xb', 'cd'], ['ab', 'cY'], 'Xb cY'],
		['cells of one row', ['ab', 'cd'], ['Xb', 'cd'], ['aY', 'cd'], 'XY cd'],
		['a row added here', ['ab', 'cd'], ['ab', 'nn', 'cd'], ['ab', 'cY'], 'ab nn cY'],
		['a row deleted there', ['ab', 'cd', 'ef'], ['Xb', 'cd', 'ef'], ['ab', 'cd'], 'Xb cd'],
		['a column added here', ['ab', 'cd'], ['abn', 'cdn'], ['Yb', 'cd'], 'Ybn cdn'],
		['a row added by both', ['ab'], ['ab', 'nn'], ['ab', 'zz'], 'ab zz nn'],
		['a row added beside edits', ['ab', 'cd'], ['Xb', 'cd', 'nn'], ['ab', 'cY'], 'Xb cY nn'],
		['a row deleted beside edits', ['ab', 'cd', 'ef'], ['cd', 'eX'], ['ab', 'Yd', 'ef'], 'Yd eX'],
		['both add a row and a column', ['ab'], ['ab', 'nn'], ['abz'], 'abz'],
	])('merges a table: %s', (_name, base, local, theirs, expected) => {
		expect(merge(base, local, theirs)).toBe(expected);
	});

	it('merges values of a chart', () => {
		const chart = (title: string, ...values: number[]) => ({
			chartData: { title, categories: values.map(String), series: [{ name: 'S', values }] },
		});
		const [merged] = rebaseSlides(
			deck(chart('T', 1, 2, 3)),
			deck(chart('T', 9, 2, 3)),
			deck(chart('Theirs', 1, 2, 7)),
		);
		expect(merged!.elements[0]).toMatchObject({
			chartData: { title: 'Theirs', series: [{ values: [9, 2, 7] }] },
		});
	});
});

describe('rebaseSlides when columns came or went', () => {
	type Cells = string[][];
	interface Data {
		columnWidths?: number[];
		rows?: { cells: { text: string }[] }[];
		categories?: string[];
		series?: { values: number[]; dataPoints?: { idx: number; fill: string }[] }[];
	}
	const table = (rows: Cells, widths = rows[0]!.map(() => 1 / rows[0]!.length)) => ({
		tableData: {
			columnWidths: widths,
			rows: rows.map((row) => ({ height: 20, cells: row.map((text) => ({ text })) })),
		},
	});
	const mergeData = (key: 'tableData' | 'chartData', ...versions: object[]): Data => {
		const [base, local, room] = versions.map((data) => [slide('p', [shape('t', { ...data })])]);
		const [element] = rebaseSlides(base!, local!, room!)[0]!.elements;
		return (element as unknown as Record<string, Data>)[key]!;
	};
	const both = (base: Cells, changed: Cells, typedIn: Cells): Cells[] =>
		[
			[changed, typedIn],
			[typedIn, changed],
		].map(([local, room]) => {
			const merged = mergeData('tableData', table(base), table(local!), table(room!));
			expect(merged.columnWidths).toHaveLength(merged.rows![0]!.cells.length);
			return merged.rows!.map((row) => row.cells.map((cell) => cell.text));
		});
	const heads = ['A', 'B', 'C'];
	const blank = ['', '', ''];

	it.each<[string, Cells, Cells, Cells, Cells]>([
		[
			'a column in the middle',
			[heads, blank],
			[
				['A', 'N', 'B', 'C'],
				['', '', '', ''],
			],
			[heads, ['', 'x', '']],
			[
				['A', 'N', 'B', 'C'],
				['', '', 'x', ''],
			],
		],
		[
			'two columns apart',
			[heads, blank],
			[
				['A', 'N', 'B', 'M', 'C'],
				['', '', '', '', ''],
			],
			[heads, ['', 'x', 'y']],
			[
				['A', 'N', 'B', 'M', 'C'],
				['', '', 'x', '', 'y'],
			],
		],
		[
			'a column taken out',
			[heads, blank, blank],
			[
				['B', 'C'],
				['', ''],
				['', ''],
			],
			[heads, ['', 'x', ''], ['', '', 'y']],
			[
				['B', 'C'],
				['x', ''],
				['', 'y'],
			],
		],
		[
			'a column and a row at once',
			[heads, ['1', '', ''], ['2', '', '']],
			[
				['A', 'N', 'B', 'C'],
				['0', '', '', ''],
				['1', '', '', ''],
				['2', '', '', ''],
			],
			[heads, ['1', '', ''], ['2', 'x', '']],
			[
				['A', 'N', 'B', 'C'],
				['0', '', '', ''],
				['1', '', '', ''],
				['2', '', 'x', ''],
			],
		],
	])('keeps a cell under its heading: %s', (_name, base, changed, typedIn, expected) => {
		expect(both(base, changed, typedIn)).toStrictEqual([expected, expected]);
	});

	it('keeps what someone typed in a blank table when a blank column comes or goes', () => {
		const rows = both([blank], [['', '', '', '']], [['', 'x', '']]);
		expect(rows.map((row) => row[0]!.join(''))).toStrictEqual(['x', 'x']);
		const fewer = both([blank], [['', '']], [['', 'x', '']]);
		expect(fewer.map((row) => row[0]!.join(''))).toStrictEqual(['x', 'x']);
	});

	it('keeps the table of the room when a changed cell could belong to either of two columns', () => {
		const changed = [['A', 'P', 'Q', 'C']];
		const typedIn = [['A', 'B by them', 'C']];
		expect(both([heads], changed, typedIn)).toStrictEqual([typedIn, changed]);
	});

	it('keeps widths that two people changed adding up to the table', () => {
		const merged = mergeData(
			'tableData',
			table([heads]),
			table([['A', 'N', 'B', 'C']], [1 / 3, 1 / 6, 1 / 6, 1 / 3]),
			table([heads], [0.2, 0.2, 0.6]),
		);
		expect(merged.columnWidths!.reduce((sum, width) => sum + width, 0)).toBeCloseTo(1);
	});

	const chart = (categories: string[], values: number[], points?: number[]) => ({
		chartData: {
			categories,
			series: [
				{
					name: 'S',
					values,
					...(points ? { dataPoints: points.map((idx) => ({ idx, fill: 'red' })) } : {}),
				},
			],
		},
	});

	it('keeps chart values and point formats with their category', () => {
		const base = chart(['a', 'b', 'c'], [0, 0, 0]);
		const typedIn = chart(['a', 'b', 'c'], [0, 7, 0], [1]);
		const added = chart(['a', 'n', 'b', 'c'], [0, 0, 0, 0]);
		const removed = chart(['b', 'c'], [0, 0]);
		for (const [changed, values, idx] of [
			[added, [0, 0, 7, 0], 2],
			[removed, [7, 0], 0],
		] as const) {
			for (const [local, room] of [
				[changed, typedIn],
				[typedIn, changed],
			]) {
				const merged = mergeData('chartData', base, local!, room!);
				expect(merged.categories).toStrictEqual(changed.chartData.categories);
				expect(merged.series).toMatchObject([{ values, dataPoints: [{ idx, fill: 'red' }] }]);
			}
		}
	});
});

describe('rebaseSlides in numbered lists', () => {
	const list = (...items: string[]) => {
		const textSegments = items.flatMap((text, index) => [
			...(index > 0 ? [{ text: '\n', style: {}, isParagraphBreak: true }] : []),
			{
				text: `${index + 1}. `,
				style: {},
				bulletInfo: { autoNumType: 'arabicPeriod', autoNumStartAt: 1, paragraphIndex: index },
			},
			{ text, style: {} },
		]);
		return [slide('s', [shape('a', { text: items.join('\n'), textSegments })])];
	};
	const shown = (slides: PptxSlide[]): string =>
		(slides[0]!.elements[0] as unknown as { textSegments: TextSegment[] }).textSegments
			.map((segment) => (segment.isParagraphBreak ? '\n' : segment.text))
			.join('');

	it.each([
		['both add at the end', ['a', 'b'], ['a', 'b', 'mine'], ['a', 'b', 'theirs']],
		['both add at the start', ['a', 'b'], ['mine', 'a', 'b'], ['theirs', 'a', 'b']],
		['one adds, one removes', ['a', 'b', 'c'], ['a', 'x', 'b', 'c'], ['a', 'b']],
		['past the tenth', [...'abcdefghi'], [...'abcdefghiX'], [...'Yabcdefghi']],
	])('counts again: %s', (_name, base, local, room) => {
		const merged = rebaseSlides(list(...base), list(...local), list(...room));
		const lines = shown(merged).split('\n');
		expect(lines.map((line) => line.split(' ')[0])).toStrictEqual(
			lines.map((_line, index) => `${index + 1}.`),
		);
		const added = [...local, ...room].filter((item) => !base.includes(item));
		const kept = base.filter((item) => local.includes(item) && room.includes(item));
		expect(lines.map((line) => line.split(' ')[1]).sort()).toStrictEqual(
			[...kept, ...added].sort(),
		);
	});
});

it('never leaves half an emoji when two people type emoji beside each other', () => {
	// U+1F600 and U+1FA00 end with the same UTF-16 code unit.
	const [first, second, third] = ['\u{1F600}', '\u{1FA00}', '\u{1F601}'];
	const deck = (text: string) => [slide('a', [shape('s', typed(text))])];
	const merged = rebaseSlides(deck(first), deck(first + second), deck(third + first));
	expect(merged).toMatchObject([{ elements: [{ text: third + first + second }] }]);
});

describe('typing by two people in one paragraph', () => {
	const merge = (base: string, mine: string, theirs: string) => {
		const [merged] = rebaseSlides(
			[slide('s', [shape('a', typed(base))])],
			[slide('s', [shape('a', typed(mine))])],
			[slide('s', [shape('a', typed(theirs))])],
		);
		const { text } = merged!.elements[0] as { text: string };
		const isTold = merged!.warnings?.some(({ code }) => code === REMOTE_EDIT_DROPPED) ?? false;
		return { text, isTold };
	};

	it.each([
		// Both changed one word: the room's stays, and the person whose word went is told.
		['Total 120 euro', 'Total 150 euro', 'Total 125 euro', 'Total 125 euro', true],
		['Due 12 March', 'Due 14 March', 'Due 22 March', 'Due 22 March', true],
		['The price is 16 17', 'The price is 17', 'The price is 66 17', 'The price is 66 17', false],
		['ab', 'aXb', 'aYb', 'aYb', true],
		['Hi', 'Hia', 'Hicat', 'Hicat', true],
		['Hi', 'Hicat', 'Hia', 'Hia', true],
		// Its neighbours are merged all the same.
		['Due 12 March', 'Now Due 14 March', 'Due 22 March, noon', 'Now Due 22 March, noon', true],
		// The same words put in by both are there once, and different ones both stay.
		['Meet Ann', 'Meet Ann and Bob', 'Meet Ann and Bob today', 'Meet Ann and Bob today', false],
		['Meet Ann', 'Meet Ann and Bob', 'Meet Ann at one', 'Meet Ann at one and Bob', false],
		// Words typed beside a changed one stay when that one does not.
		['by epsilon', 'by new epsilom', 'by upsilon', 'by new upsilon', true],
		['Total 150 euro', 'Total 125 units euro', 'Total 175 euro', 'Total 175 units euro', true],
		['beta 150 off', '175 off', 'better 150 off', 'better 175 off', false],
		['at 2024 on', 'at noon 19 on', 'at 3 on', 'at noon 3 on', true],
		// Where a word was put in before the changed one, the other's goes there too, not into that one.
		['2024 net', 'Ann 2024 net', 'about 78720 net', 'about Ann 78720 net', false],
		['2024 net', 'about 78720 net', 'Ann 2024 net', 'Ann about 78720 net', false],
		['house net', 'red house net', 'big mouse net', 'big red mouse net', false],
		// Which one is the changed one cannot be told: nothing goes.
		['a b c', 'x y z c', 'a six c', 'x six y z c', false],
		['a gamma d', 'a one two d', 'a six d', 'a six one two d', false],
		['note ', 'note  mine', 'note b', 'note b mine', false],
		// What one typed stays in the words that the other took out.
		['note', '', 'note more', 'note more', false],
		['note', 'note more', '', 'note more', false],
		['a long sentence', '', 'a very long sentence', 'a very long sentence', false],
		['one two three four', 'one three four', 'one two four', 'one four', false],
	])('of %s as %s and %s makes %s', (base, mine, theirs, text, isTold) => {
		expect(merge(base, mine, theirs)).toStrictEqual({ text, isTold });
	});

	it('keeps new words whole where the other put in a paragraph', () => {
		const deck = (...lines: string[]) => {
			const textSegments = lines.flatMap((text, index) => [
				...(index > 0 ? [{ text: '\n', style: {}, isParagraphBreak: true }] : []),
				{ text, style: {} },
			]);
			return [slide('a', [shape('s', { textSegments })])];
		};
		const merged = rebaseSlides(
			deck('', 'Beta2w Li20w 61012 Gamma3w', 'Delta4w 49122 Epsilon5w', 'Mi11wEta7w'),
			// The word behind the break was replaced together with it: no letter of it is in " Le25w".
			deck('', 'Beta2w Li20w 61012 ', 'Gamma3w Lo29w Le25w', 'La27w 49122 Li26w', 'Mi11wEta7w'),
			deck('', 'Beta2w Li20w 61012 Gamma3w', '', 'Delta4w 49122 Epsilon5w', 'Mi11wEta7w'),
		);
		const { textSegments } = merged[0]!.elements[0] as unknown as { textSegments: TextSegment[] };
		const lines = textSegments.map((run) => (run.isParagraphBreak ? '\n' : run.text)).join('');
		expect(lines.split('\n')).toStrictEqual([
			'',
			'Beta2w Li20w 61012 ',
			'Gamma3w Lo29w Le25w',
			'',
			'La27w 49122 Li26w',
			'Mi11wEta7w',
		]);
	});

	it('keeps the formatting of the letters a changed word still has', () => {
		const deck = (...runs: unknown[]) => [slide('a', [shape('s', { textSegments: runs })])];
		const merged = rebaseSlides(
			deck({ text: 'one two', style: {} }),
			deck({ text: 'one two', style: { bold: true } }),
			deck({ text: 'one twofold', style: {} }),
		);
		expect(merged[0]!.elements[0]).toMatchObject({
			textSegments: [
				{ text: 'one two', style: { bold: true } },
				{ text: 'fold', style: {} },
			],
		});
	});

	const random = (seed: number) => {
		let state = seed;
		return (count: number): number => {
			state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
			return (state >> 8) % count;
		};
	};
	const sorted = (text: string): string => [...text.replaceAll(' ', '')].sort().join('');

	it('keeps every word two people type, however alike the words are', () => {
		const below = random(7);
		let count = 0;
		const word = (): string =>
			`${Array.from({ length: 1 + below(4) }, () => 'aab'.charAt(below(3))).join('')}${++count}`;
		const typeInto = (words: readonly string[]): string => {
			const next = [...words];
			for (let times = 1 + below(3); times > 0; times--) {
				next.splice(below(next.length + 1), 0, ...Array.from({ length: 1 + below(3) }, word));
			}
			return next.join(' ');
		};
		const wrong: unknown[] = [];
		const check = (base: string, mine: string, theirs: string): void => {
			const { text, isTold } = merge(base, mine, theirs);
			if (isTold || sorted(text + base) !== sorted(mine + theirs)) {
				wrong.push([base, mine, theirs, text]);
			}
		};
		check('<0:19>s1c<1:15>', '<1:105><0:19>s1c<1:43><1:15>', '<0:75><0:19>s1c<1:15><2:50>');
		for (let round = 0; round < 3000; round++) {
			const base = Array.from({ length: below(6) }, word);
			check(base.join(' '), typeInto(base), typeInto(base));
		}
		expect(wrong).toStrictEqual([]);
	});

	it('loses no letter without saying so, wherever they are typed', () => {
		const below = random(7);
		const letters = (count: number): string =>
			Array.from({ length: count }, () => 'aab: '.charAt(below(5))).join('');
		const typeInto = (text: string): string => {
			let next = text;
			for (let times = 1 + below(3); times > 0; times--) {
				const at = below(next.length + 1);
				next = next.slice(0, at) + letters(1 + below(6)) + next.slice(at);
			}
			return next;
		};
		const count = (text: string, letter: string): number => text.split(letter).length - 1;
		const wrong: unknown[] = [];
		for (let round = 0; round < 3000; round++) {
			const base = letters(below(10));
			const [mine, theirs] = [typeInto(base), typeInto(base)];
			const { text, isTold } = merge(base, mine, theirs);
			const isKept = ['a', 'b'].every((letter) => {
				// What both typed alike is there once.
				return count(text, letter) >= Math.max(count(mine, letter), count(theirs, letter));
			});
			if (!isTold && !isKept) {
				wrong.push([base, mine, theirs, text]);
			}
		}
		expect(wrong).toStrictEqual([]);
	});

	it('never makes a word that is in none of the versions', () => {
		const { below, change, sentence } = randomTexts(23);
		const wrong: unknown[] = [];
		for (let round = 0; round < 5000; round++) {
			const base = sentence(below(7));
			const [mine, theirs] = [change(base), change(base)];
			const { text } = merge(base, mine, theirs);
			const made = inventedWords(text, [base, mine, theirs]);
			if (made.length > 0) {
				wrong.push([base, mine, theirs, text, made]);
			}
		}
		expect(wrong).toStrictEqual([]);
	});
});
