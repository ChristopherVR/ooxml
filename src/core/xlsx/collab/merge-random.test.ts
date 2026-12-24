// Random edits of two versions of a workbook, settled at random. Each item has a name in column A
// and its own remark in column C, so an edit that lands at another item shows.
import { describe, expect, it } from 'vitest';
import type { MergeSide } from '../../text/merge-overlap';
import type { CellRange } from '../address';
import { getCell } from '../cells';
import { createEditSession } from '../edit/session';
import type { Workbook, Worksheet } from '../model';
import { loadXlsx } from '../read/load';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/save';
import { newProblems, problems } from './merge-checks';
import { readEntries } from './merge-entries';
import { MergePackage } from './merge-package';
import type { Versions } from './merge-prepare';
import { mergeWorkbookSnapshots } from './merge-snapshots';

type Session = ReturnType<typeof createEditSession>;
type Pick = (count: number) => number;
/** A small repeatable generator (mulberry32). */
const generator =
	(seed: number): Pick =>
	(count) => {
		seed = (seed + 0x6d2b79f5) | 0;
		let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
		t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
		return Math.floor((((t ^ (t >>> 14)) >>> 0) / 4_294_967_296) * count);
	};
const area = (r1: number, c1: number, r2: number, c2: number): CellRange => ({
	start: { row: r1, col: c1 },
	end: { row: r2, col: c2 },
});

const ROWS = 8;
const itemAt = (sheet: Worksheet | undefined, row: number) => {
	const value = sheet && getCell(sheet, row, 0)?.value;
	return typeof value === 'string' && value.startsWith('item') ? value : undefined;
};

function fill(own: Session, pick: Pick): void {
	own.addSheet('Second');
	own.addSheet('Total');
	for (const sheet of [0, 1]) {
		own.setRangeValues(sheet, { row: 0, col: 0 }, [['Item', 'Amount', 'Remark']]);
		for (let row = 1; row <= ROWS; row++)
			own.setRangeValues(sheet, { row, col: 0 }, [[`item ${sheet}-${row}`, pick(5), null]]);
		own.setCellInput(sheet, 14, 1, '=SUM(B2:B9)');
	}
	own.createTable(1, area(0, 0, ROWS, 2), true);
	own.setCellInput(2, 0, 0, '=Sheet1!B15+Second!B15');
	own.setCellInput(2, 1, 0, `=Sheet1!B${2 + pick(ROWS)}`);
	own.setDefinedName({ name: 'Best', formula: 'Sheet1!$B$4' });
	own.setCellInput(2, 2, 0, '=Best*2');
	own.addConditionalFormat(0, {
		ranges: [area(1, 1, ROWS, 1)],
		rules: [
			{
				type: 'cellIs',
				operator: 'greaterThan',
				formulas: ['3'],
				priority: 1,
				style: { font: { bold: true } },
			},
		],
	});
}

/** One random edit; one that the state of the workbook does not allow is left out. */
function edit(own: Session, pick: Pick, who: string): void {
	const { sheets } = own.workbook;
	const at = pick(sheets.length);
	const sheet = sheets[at]!;
	const row = 1 + pick(ROWS);
	const actions: (() => unknown)[] = [
		...Array.from({ length: 5 }, () => () => {
			const item = itemAt(sheet, row);
			if (item) own.setCellInput(at, row, 2, `${who} for ${item}`);
		}),
		() => own.setCellInput(at, row, 1, String(10 + pick(90))),
		() => own.setCellInput(at, 20 + pick(4), 5 + pick(3), `${who} ${pick(99)}`),
		() => own.setCellInput(at, 20 + pick(4), 5, `=SUM(Sheet1!B2:B${3 + pick(6)})`),
		() => own.setCellInput(at, 24, 5, '=SUM(Table1[Amount])'),
		() => own.setCellInput(at, 25, 5, `=SEQUENCE(${2 + pick(4)})`),
		() => own.setCellInput(1, 0, pick(3), `Head ${who} ${pick(9)}`),
		() => own.insertRows(at, row, 1 + pick(2)),
		() => own.deleteRows(at, row, 1),
		() => own.insertColumns(at, 1, 1),
		() => own.deleteColumns(at, 1, 1),
		() => own.sort(at, area(1, 0, ROWS, 2), [{ col: 1, descending: pick(2) === 0 }], false),
		() => own.merge(at, area(20 + pick(3), 5, 23, 6 + pick(2)), 'all' as never),
		() => own.setComment(at, { row, col: 4 }, `${who} ${pick(9)}`, who, pick(2) === 0),
		() => own.setRowHeight(at, [row], 20 + pick(20)),
		() => own.setColumnWidth(at, [pick(4)], 80 + pick(50)),
		() => own.applyStyle(at, [area(row, 0, row, 2)], { font: { bold: true } } as never),
		() => own.setHyperlink(at, area(row, 0, row, 0), { target: `https://example.org/${who}` }),
		() =>
			own.addConditionalFormat(at, {
				ranges: [area(1, 1, row, 1)],
				rules: [
					{
						type: 'cellIs',
						operator: 'lessThan',
						formulas: [String(pick(9))],
						priority: 2,
						style: { font: { italic: true } },
					},
				],
			}),
		() =>
			own.setDataValidation(
				at,
				{ ranges: [area(1, 1, row, 1)], type: 'whole', formula1: '0', formula2: `${pick(500)}` },
				area(1, 1, row, 1),
			),
		() => own.setAutoFilter(0, area(0, 0, ROWS, 2)),
		() => own.filterColumn(at, 1, [String(pick(5)), String(pick(5))]),
		() => own.setPageSetup(at, { orientation: pick(2) ? 'landscape' : 'portrait' }),
		() => own.setDefinedName({ name: 'Best', formula: `Sheet1!$B$${2 + pick(ROWS)}` }),
		() => own.deleteDefinedName('Best'),
		() => own.setDefinedName({ name: `New_${pick(3)}`, formula: `Second!$B$${2 + pick(ROWS)}` }),
		() => own.renameSheet(at, `${who} ${pick(3)}`),
		() => own.addSheet(pick(2) ? 'Added' : undefined),
		() => sheets.length > 1 && own.deleteSheet(at),
		() => own.moveSheet(at, pick(sheets.length)),
		() => own.duplicateSheet(at),
		() => own.updateTable(1, 0, { name: `Tab_${who}`, displayName: `Tab_${who}` }),
		() => own.createTable(at, area(30, 0, 32, 1), true),
		() =>
			own.addChart(at, {
				chartType: 'column',
				title: `${who} chart`,
				showLegend: true,
				series: [{ valuesRef: `'${sheet.name}'!$B$2:$B$${row + 1}`, categories: [], values: [] }],
				anchor: {
					from: { row: 40, col: 1, rowOffset: 0, colOffset: 0 },
					to: { row: 50, col: 6, rowOffset: 0, colOffset: 0 },
				},
			}),
	];
	try {
		actions[pick(actions.length)]!();
	} catch {
		// Not possible there, for example in a table.
	}
}

/** The entries of files by the ids of their sheets, which a merge keeps. */
async function readAll(files: Uint8Array[]): Promise<Map<string, string>[]> {
	const versions = await Promise.all(
		files.map(async (bytes) => {
			const book = await loadXlsx(bytes);
			return { book, own: new MergePackage(new Map(book.source!.parts)) };
		}),
	);
	return readEntries(versions as unknown as Versions).versions.map(({ entries, book }) => {
		const names = book.sheets.map(({ name, sheetId }) => [name, `sheet${sheetId}`] as const);
		names.sort(([a], [b]) => b.length - a.length);
		const plain = (value: unknown) =>
			names.reduce(
				(text, [name, id]) =>
					text.replaceAll(`'${name}'!`, `${id}!`).replaceAll(`${name}!`, `${id}!`),
				JSON.stringify(sorted(value)),
			);
		return new Map(
			[...entries]
				.filter(([key]) => !/\/(?:self|role)\/|^book\/(?:theme|root)/u.test(key))
				.map(([key, value]) => [key, plain(value)]),
		);
	});
}
/** Without names of parts, and with the fields of each object in one order. */
const sorted = (value: unknown): unknown =>
	Array.isArray(value)
		? value.map(sorted)
		: value && typeof value === 'object'
			? Object.fromEntries(
					Object.entries(value)
						.filter(([key]) => key !== 'partName')
						.sort(([a], [b]) => (a < b ? -1 : 1))
						.map(([key, item]) => [key, sorted(item)]),
				)
			: value;

/** No item twice in its sheet, and no remark beside another item. */
function checkItems(book: Workbook, seed: string): void {
	for (const sheet of book.sheets) {
		const items: string[] = [];
		for (const [row, cells] of sheet.rows) {
			const texts = [...cells.values()].map(({ value }) => String(value ?? ''));
			const item = texts.find((text) => /^item \d-\d$/u.test(text));
			if (item) items.push(item);
			const remark = texts.find((text) => / for item/u.test(text));
			if (remark)
				expect(remark.split(' for ')[1], `${seed}, row ${row} of ${sheet.name}`).toBe(item);
		}
		expect(new Set(items).size, `${seed}, items of ${sheet.name}`).toBe(items.length);
	}
}

/** The items that the formulas of the start name: one by a sheet, one by a name, and all in a sum. */
function referred(book: Workbook): Record<string, string> {
	const out: Record<string, string> = {};
	const itemsOf = (sheet: Worksheet, first: number, last: number) =>
		[...sheet.rows]
			.filter(([row]) => row + 1 >= first && row + 1 <= last)
			.flatMap(([row]) => itemAt(sheet, row) ?? [])
			.sort()
			.join();
	const named = (formula: string | undefined) => {
		const [, name, row] = /^'?([^'!]+)'?!\$?[A-Z]\$?(\d+)$/u.exec(formula ?? '') ?? [];
		const sheet = book.sheets.find((own) => own.name === name);
		return sheet && itemsOf(sheet, Number(row), Number(row));
	};
	const total = book.sheets.find(({ sheetId }) => sheetId === 3);
	const reference = named(total && getCell(total, 1, 0)?.formula);
	if (reference) out.reference = reference;
	const name = named(book.definedNames.find((own) => own.name === 'Best')?.formula);
	if (name) out.name = name;
	for (const sheet of book.sheets.filter(({ sheetId }) => sheetId < 3)) {
		for (const cells of sheet.rows.values())
			for (const [col, { formula }] of cells) {
				const [, first, last] = /^SUM\([A-Z](\d+):[A-Z](\d+)\)$/u.exec(formula ?? '') ?? [];
				if (first && col < 4)
					out[`sum ${sheet.sheetId}`] = itemsOf(sheet, Number(first), Number(last));
			}
		out[`all ${sheet.sheetId}`] = itemsOf(sheet, 1, 100);
	}
	return out;
}

/** A formula of the merged workbook names what it named in one of the versions. */
function checkReferences(book: Workbook, versions: readonly Workbook[], seed: string): void {
	const own = referred(book);
	const known = versions.map(referred);
	for (const key of ['reference', 'name'])
		if (own[key])
			expect(
				known.map((version) => version[key]),
				`${seed} ${key}`,
			).toContain(own[key]);
	for (const id of [1, 2])
		if (own[`sum ${id}`] !== undefined && own[`sum ${id}`] !== own[`all ${id}`])
			expect(
				known.map((version) => version[`sum ${id}`] !== version[`all ${id}`]),
				`${seed}: the sum of sheet ${id} leaves out an item`,
			).toContain(true);
}

const withoutSheet = (text: string) => text.replace(/^.*? (?=refers)/u, '').replace(/^.*!/u, '');

const COUNT = Number(process.env.OOXML_MERGE_SEEDS ?? 60);
const FIRST = Number(process.env.OOXML_MERGE_FIRST ?? 1);

async function filesOf(seed: number) {
	const pick = generator(seed);
	const start = createEditSession(createWorkbook({ sheets: ['Sheet1'] }));
	fill(start, pick);
	const base = await saveXlsx(start.workbook);
	const version = async (who: string) => {
		const own = createEditSession(await loadXlsx(base));
		for (let count = 1 + pick(5); count > 0; count--) edit(own, pick, who);
		return saveXlsx(own.workbook);
	};
	return { files: [base, await version('ann'), await version('bob')] as const, pick };
}

describe('random choices for random edits', () => {
	it.each(Array.from({ length: COUNT }, (_, at) => FIRST + at))(
		'lead to a consistent workbook with every part from one of the versions: %i',
		async (seed) => {
			const { files, pick } = await filesOf(seed);
			const name = `seed ${seed}`;
			const settle = async (side: () => MergeSide) => {
				const choices: Record<string, MergeSide> = {};
				for (let round = 0; round < 4; round++) {
					const result = await mergeWorkbookSnapshots(...files, { choices });
					if (result.status === 'merged') return result.bytes;
					expect(result.overlaps, `${name}: ${result.issues.join()}`).toBeDefined();
					for (const { id, place } of result.overlaps!) {
						expect(place[0]!.kind, `${name}: ${result.issues.join()}`).not.toBe('document');
						choices[id] ??= side();
					}
				}
				throw new Error(`${name}: no end of overlaps`);
			};
			const mine = await settle(() => 'mine');
			const theirs = await settle(() => 'theirs');
			const mixed = await settle(() => (pick(2) ? 'mine' : 'theirs'));
			const books = await Promise.all(files.map((bytes) => loadXlsx(bytes)));
			for (const [side, bytes] of Object.entries({ mine, theirs, mixed })) {
				const book = await loadXlsx(bytes);
				checkItems(book, `${name} ${side}`);
				checkReferences(book, books, `${name} ${side}`);
				// A sheet can have another name in the version with the same reference.
				const known = new Set(
					books.flatMap((own) => [...problems(own, [...books, book])]).map(withoutSheet),
				);
				const found = newProblems(book, books).map(withoutSheet);
				expect(
					found.filter((text) => !known.has(text)),
					`${name} ${side}`,
				).toEqual([]);
			}
			// What was not in conflict is the same whatever was chosen.
			const [a, b, c] = await readAll([mine, theirs, mixed]);
			for (const key of new Set([...a!.keys(), ...b!.keys(), ...c!.keys()])) {
				const [left, right, own] = [a, b, c].map((entries) => entries!.get(key));
				if (own !== left && own !== right)
					expect.soft(own, `${name}: ${key} ${left} ${right}`).toBe(left);
			}
		},
		60_000,
	);
});
