// What the table buttons of Word made of random tables (`__fixtures__/table-column-edits`).
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import type { Table, TableCell } from './model';
import { tableGrid } from './table-grid';
import { deleteColumns, deleteRow, insertColumn, insertRow } from './table-structure';
import { splitCell } from './table-structure-split';
import { eighthPoints, twips } from './units';

interface Recorded {
	action: string;
	arg?: [rows: number, columns: number];
	rtl?: boolean;
	width?: string;
	grid: number[];
	row: number;
	index: number;
	before: string[];
	after: { grid: number[]; rows: string[] } | null | 'refused';
}
const casesOf = (name: string) =>
	(
		JSON.parse(
			readFileSync(
				new URL(`./__fixtures__/table-column-edits/${name}.json`, import.meta.url),
				'utf8',
			),
		) as { cases: Recorded[] }
	).cases;

let serial = 0;
const newId = () => `new-${++serial}`;

/** A table from its rows as text: `text:span^`, `.` for no text, `(n)` for columns left out. */
function tableOf(grid: readonly number[], lines: readonly string[]): Table {
	const rowProperties: NonNullable<Table['rowProperties']> = [];
	const rows = lines.map((line) => {
		let [, before] = /^\((\d+)\) /.exec(line) ?? [];
		before ??= '0';
		let covered = Number(before);
		const cells = line.replace(/^\(\d+\) /, '').split(' ');
		const row = cells.map((source): TableCell => {
			const [, text, span = '1', merge] = /^(\w+|\.)(?::(\d+))?([\^|])?$/.exec(source)!;
			const start = covered;
			covered += Number(span);
			return {
				paragraphs: [
					{ type: 'paragraph', id: newId(), runs: [{ text: text === '.' ? '' : text! }] },
				],
				widthTwips: twips(grid.slice(start, covered).reduce((sum, width) => sum + width, 0)),
				...(span !== '1' && { gridSpan: Number(span) }),
				...(merge && { verticalMerge: merge === '^' ? 'restart' : 'continue' }),
			};
		});
		const after = grid.length - covered;
		rowProperties.push({
			...(before !== '0' && { gridBefore: Number(before) }),
			...(after > 0 && { gridAfter: after }),
		});
		return row;
	});
	return { type: 'table', id: 't', grid: grid.map((width) => twips(width)), rows, rowProperties };
}

function apply(table: Table, { action, arg, rtl, row, index }: Recorded): Table | undefined {
	const { col, span } = tableGrid(table)!.rows[row]![index]!;
	switch (action) {
		case 'colLeft':
			return insertColumn(table, col, rtl ? 'right' : 'left', newId, row);
		case 'colRight':
			return insertColumn(table, col, rtl ? 'left' : 'right', newId, row);
		case 'colDelete':
			return deleteColumns(table, col, col + span - 1);
		case 'rowAbove':
			return insertRow(table, row, 'above', newId);
		case 'rowBelow':
			return insertRow(table, row, 'below', newId);
		case 'rowDelete':
			return deleteRow(table, row);
		default:
			return splitCell(table, row, index, arg![0], arg![1], newId);
	}
}

/** Each row's cells with the edges they have on the grid, in twips. */
function placed(table: Table) {
	const edges = [0];
	for (const width of table.grid!) edges.push(edges.at(-1)! + width);
	return tableGrid(table)!.rows.map((cells) =>
		cells.map(({ cell, col, span }) => ({
			text: `${cell.paragraphs[0]!.runs[0]!.text}${{ restart: '^', continue: '|', '': '' }[cell.verticalMerge ?? '']}`,
			from: edges[col]!,
			to: edges[col + span]!,
		})),
	);
}

/** Word does not split the first cell of a merge in its object model, and has a lower limit there. */
const SPLIT_REFUSED_BY_WORD = [
	['word-buttons', 9],
	['word-held-out', 143],
] as const;
/** Word deletes another row than the one of the cursor here; the rows above are merged whole. */
const KNOWN_TO_DIFFER = [['word-held-out', 152]] as const;
const listed = (list: readonly (readonly [string, number])[], file: string, index: number) =>
	list.some(([name, at]) => name === file && at === index);

describe.each(['word-buttons', 'word-held-out'])('the table buttons of Word: %s', (file) => {
	const cases = casesOf(file).map((entry, index) => ({ entry, index }));

	it.each(
		cases
			.filter(({ index }) => !listed([...SPLIT_REFUSED_BY_WORD, ...KNOWN_TO_DIFFER], file, index))
			.map(({ entry, index }) => [`${index} ${entry.action}: ${entry.before.join(' / ')}`, entry]),
	)('%s', (_name, entry) => {
		const next = apply(tableOf(entry.grid, entry.before), entry);
		if (entry.after === null) {
			expect(next).toBeUndefined();
			return;
		}
		const wanted = entry.after as { grid: number[]; rows: string[] };
		const word = placed(tableOf(wanted.grid, wanted.rows));
		const ours = placed(next!);
		const texts = (rows: typeof ours) => rows.map((cells) => cells.map(({ text }) => text));
		expect(texts(ours)).toEqual(texts(word));
		// Word fits a table with a percentage width again: its columns there are not compared.
		if (entry.width === 'pct') return;
		ours.forEach((cells, row) =>
			cells.forEach(({ from, to }, index) => {
				expect(Math.abs(from - word[row]![index]!.from)).toBeLessThanOrEqual(2);
				expect(Math.abs(to - word[row]![index]!.to)).toBeLessThanOrEqual(2);
			}),
		);
	});
});

describe('the cell of a new column', () => {
	const side = (color: string) => ({
		style: 'single' as const,
		sizeEighthPoints: eighthPoints(4),
		color,
	});
	const bordered = (name: string) => ({
		top: side(`${name}1`),
		left: side(`${name}2`),
		bottom: side(`${name}3`),
		right: side(`${name}4`),
	});
	const table = (): Table => {
		const made = tableOf([1000, 1500], ['A B']);
		made.rows[0]![0]!.borders = bordered('A');
		made.rows[0]![1]!.borders = bordered('B');
		made.rows[0]![1]!.shadingFill = 'EEEEEE';
		made.rows[0]![1]!.margins = { left: twips(300) };
		return made;
	};

	it('looks like the cell it goes before, and shares its border with it', () => {
		const added = insertColumn(table(), 0, 'right', newId)!.rows[0]![1]!;
		expect(added).toMatchObject({ widthTwips: 1500, shadingFill: 'EEEEEE' });
		expect(added.borders).toEqual({ ...bordered('B'), right: side('B2') });
		expect(added.margins).toBeUndefined();
	});

	it('takes every border of the first or last cell at the edges of the table', () => {
		expect(insertColumn(table(), 0, 'left', newId)!.rows[0]![0]!.borders).toEqual(bordered('A'));
		expect(insertColumn(table(), 1, 'right', newId)!.rows[0]![2]!.borders).toEqual(bordered('B'));
	});
});

describe('tables stay valid', () => {
	it('through long runs of edits', () => {
		let seed = 7;
		const pick = (count: number) => {
			seed = (seed * 1103515245 + 12345) % 2147483648;
			return Math.floor((seed / 2147483648) * count);
		};
		const actions = ['colLeft', 'colRight', 'colDelete', 'rowAbove', 'rowBelow', 'split'];
		for (const entry of [...casesOf('word-buttons'), ...casesOf('word-held-out')]) {
			let table = tableOf(entry.grid, entry.before);
			for (let step = 0; step < 6; step++) {
				const row = pick(table.rows.length);
				const next = apply(table, {
					...entry,
					action: actions[pick(actions.length)]!,
					arg: [1, 2],
					row,
					index: pick(table.rows[row]!.length),
				});
				if (!next) continue;
				expect(tableGrid(next)).toBeDefined();
				for (const [index, cells] of next.rows.entries()) {
					const { gridBefore = 0, gridAfter = 0 } = next.rowProperties?.[index] ?? {};
					const covered = cells.reduce((sum, cell) => sum + (cell.gridSpan ?? 1), 0);
					expect(gridBefore + covered + gridAfter).toBe(next.grid!.length);
				}
				table = next;
			}
		}
	});
});
