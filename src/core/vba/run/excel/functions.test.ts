import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseAddress } from '../../../xlsx/address';
import { getCell } from '../../../xlsx/cells';
import { createEditSession } from '../../../xlsx/edit/session';
import { cellError, type CellValue } from '../../../xlsx/model';
import { createWorkbook } from '../../../xlsx/workbook';
import { engineNames } from './functions';
import { excelHostExtras } from './index';
import { VbaHostObjects } from '../host-objects';
import { excelVbaHost, type VbaWorksheetPort } from '../office-excel';
import { VbaRunner } from '../runner';
import { channel } from '../test-channel';
import type { VbaWireValue } from '../wire';

type Arg =
	| string
	| number
	| boolean
	| { range: string }
	| { missing: true }
	| { empty: true }
	| { array: unknown[] };
type Expected =
	| number
	| string
	| boolean
	| { error: true }
	| { missing: true }
	| { array: (number | string | boolean | { error: true })[][] };
interface Fixture {
	data: Record<string, number | string | { error: string }>;
	cases: { name: string; args: Arg[]; result: Expected }[];
}

function setup(data: Fixture['data'] = {}, sheetName = 'Data') {
	const workbook = createWorkbook();
	const session = createEditSession(workbook, { recalc: false });
	for (const [address, value] of Object.entries(data)) {
		const at = parseAddress(address)!;
		session.setCellValue(0, at.row, at.col, typeof value === 'object' ? cellError('#N/A') : value);
	}
	workbook.sheets[0]!.name = sheetName;
	const objects = new VbaHostObjects();
	let evaluations = 0;
	const sheet: VbaWorksheetPort = {
		name: sheetName,
		read: (row, col) => getCell(workbook.sheets[0]!, row, col)?.value ?? null,
		write: (area, values) => {
			session.setCellValue(0, area.start.row, area.start.col, values[0]![0] as CellValue);
		},
	};
	const bindings = excelVbaHost({
		extras: excelHostExtras,
		name: () => 'Book.xlsm',
		activeSheet: () => 0,
		readOnly: () => false,
		evaluate: (formula) => {
			evaluations++;
			return session.calc.evaluateArray(formula, { sheet: 0, row: 0, col: 0 });
		},
		sheets: () => [sheet],
	})(objects);
	return { objects, bindings, evaluations: () => evaluations };
}

async function run(body: string, data?: Fixture['data'], sheetName?: string) {
	const { objects, bindings, evaluations } = setup(data, sheetName);
	const runner = new VbaRunner({ start: channel, objects });
	try {
		await runner.load({
			...bindings,
			modules: [{ name: 'Main', kind: 'standard', source: 'Option Explicit\n' + body }],
		});
		return { result: await runner.run('Main.Go'), evaluations };
	} finally {
		runner.dispose();
	}
}

const go = (expression: string) => `Function Go() As Variant\nGo = ${expression}\nEnd Function`;

function vbaText(value: string) {
	return (
		'"' +
		value
			.replaceAll('"', '""')
			.replace(/[\u0000-\u001f]/g, (c) => `" & Chr(${c.charCodeAt(0)}) & "`) +
		'"'
	);
}

const scalarOf = (value: VbaWireValue): number | string | boolean | { error: true } => {
	if (value.t === 'error') return { error: true };
	if (value.t === 'string' || value.t === 'boolean') return value.v;
	if (value.t === 'empty') return 0;
	return Number((value as { v: number }).v);
};

/** Rows of a wire array, whatever its bounds. */
function rowsOf(value: VbaWireValue) {
	if (value.t !== 'array') return undefined;
	const [first, second] = value.bounds;
	const rows = second ? first![1] - first![0] + 1 : 1;
	const cols = second ? second[1] - second[0] + 1 : first![1] - first![0] + 1;
	return Array.from({ length: rows }, (_, r) =>
		Array.from({ length: cols }, (_, c) => scalarOf(value.items[c * rows + r]!)),
	);
}

function same(actual: unknown, expected: unknown) {
	if (typeof expected === 'number' && typeof actual === 'number')
		expect(actual).toBeCloseTo(
			expected,
			9 - Math.max(0, Math.ceil(Math.log10(Math.abs(expected) || 1))),
		);
	else expect(actual).toEqual(expected);
}

describe('WorksheetFunction through the formula engine', () => {
	const fixture = JSON.parse(
		readFileSync(
			new URL('../../__fixtures__/excel-worksheet-functions.json', import.meta.url),
			'utf8',
		).replace(/^\uFEFF/, ''),
	) as Fixture;

	// The expected results are what desktop Excel gives the same call as a formula over the same
	// data (scripts/vba-worksheet-functions-fixture.ps1). A formula error value is a raised 1004.
	it.each(fixture.cases.map((c, i) => [`${c.name}(${JSON.stringify(c.args)})`, c, i] as const))(
		'%s matches Excel',
		async (_title, { name, args, result }, index) => {
			const lines: string[] = [];
			const text = args.map((arg) => {
				if (typeof arg === 'string') return vbaText(arg);
				if (typeof arg === 'number' || typeof arg === 'boolean') return String(arg);
				if ('range' in arg) return `Range("${arg.range}")`;
				if ('missing' in arg) return '';
				if ('empty' in arg) return 'Empty';
				const rows = arg.array;
				if (!Array.isArray(rows[0])) return `Array(${rows.join(', ')})`;
				const grid = rows as number[][];
				const variable = `grid${index}`;
				lines.push(`Dim ${variable}(1 To ${grid.length}, 1 To ${grid[0]!.length}) As Variant`);
				grid.forEach((row, r) =>
					row.forEach((v, c) => lines.push(`${variable}(${r + 1}, ${c + 1}) = ${v}`)),
				);
				return variable;
			});
			const body = `Function Go() As Variant\n${lines.join('\n')}\nGo = WorksheetFunction.${name}(${text.join(', ')})\nEnd Function`;
			const { result: outcome } = await run(body, fixture.data);
			if (typeof result === 'object' && 'missing' in result) {
				expect(outcome).toMatchObject({ ok: false, error: { number: 438 } });
			} else if (typeof result === 'object' && 'error' in result) {
				expect(outcome).toMatchObject({ ok: false, error: { number: 1004 } });
			} else {
				expect(outcome).toMatchObject({ ok: true });
				const value = outcome.value!;
				if (typeof result === 'object') {
					const rows = rowsOf(value)!;
					expect(rows.length).toBe(result.array.length);
					result.array.forEach((row, r) => row.forEach((v, c) => same(rows[r]![c], v)));
				} else if (value.t === 'array') {
					same(rowsOf(value)![0]![0], result);
				} else same(scalarOf(value), result);
			}
		},
	);

	it('has an Excel result for every function it offers, and Excel has them all', () => {
		const names = new Set(fixture.cases.map((c) => c.name));
		expect(engineNames.filter((name) => !names.has(name))).toEqual([]);
		const absent = fixture.cases.filter(
			(c) => typeof c.result === 'object' && 'missing' in c.result,
		);
		expect(absent.map((c) => c.name).filter((name) => engineNames.includes(name))).toEqual([]);
	});

	it('sees cells the macro wrote a moment before, on a sheet whose name needs quotes', async () => {
		const { result } = await run(
			`Function Go() As Variant\nRange("A1").Value = 5\nRange("A2").Value = 7\nGo = WorksheetFunction.Large(Range("A1:A4"), 1) & "," & WorksheetFunction.CountBlank(Range("A1:A4"))\nEnd Function`,
			{},
			"Bob's Data",
		);
		expect(result).toMatchObject({ ok: true, value: { t: 'string', v: '7,2' } });
	});

	it('returns a one-element array from Transpose and MMult, as Excel does', async () => {
		for (const call of [
			'WorksheetFunction.Transpose(Array(5))',
			'WorksheetFunction.MMult(Array(2), Array(3))',
		]) {
			const { result } = await run(go(call));
			expect(result.value?.t).toBe('array');
			expect(rowsOf(result.value!)).toEqual([[call.includes('MMult') ? 6 : 5]]);
		}
	});

	it('returns a plain value from Transpose of one cell or one value, as Excel does', async () => {
		for (const call of ['Transpose(5)', 'Transpose(Range("A1"))', 'Transpose(Empty)']) {
			const { result } = await run(go(`WorksheetFunction.${call}`));
			expect(result.ok).toBe(true);
			expect(result.value?.t).not.toBe('array');
		}
	});

	it('handles an array result as a VBA array and an array where a scalar is expected', async () => {
		const out = await run(go('WorksheetFunction.Transpose(Array(1, 2))'));
		expect(out.result.value?.t).toBe('array');
		expect(rowsOf(out.result.value!)).toEqual([[1], [2]]);
		const lifted = await run(go('WorksheetFunction.Round(Array(1.26, 2.35), 1)'));
		expect(rowsOf(lifted.result.value!)).toEqual([[1.3, 2.4]]);
	});

	it('keeps quotes, line breaks, extreme numbers, dates, currency and errors as written', async () => {
		const cases: [string, string][] = [
			[`WorksheetFunction.Substitute("a""b" & vbLf & "c", """", "'")`, `a'b\nc`],
			[`WorksheetFunction.Rept("é€", 2)`, 'é€é€'],
			[`WorksheetFunction.Round(1.5E+300, 0) / 1E+300`, '1.5'],
			[`WorksheetFunction.Round(1.5E-300, 0) = 0`, 'true'],
			[`WorksheetFunction.Text(CDate("2024-03-05"), "yyyy-mm-dd")`, '2024-03-05'],
			[`WorksheetFunction.Round(CCur(12.345), 2)`, '12.35'],
			[`WorksheetFunction.IfError(CVErr(2042), "fallback")`, 'fallback'],
			[`WorksheetFunction.Round(-0.5, 0)`, '-1'],
		];
		for (const [expression, expected] of cases) {
			const { result } = await run(go(expression));
			expect(result, expression).toMatchObject({ ok: true });
			const value = result.value!;
			expect(
				String('v' in value ? value.v : '')
					.toLowerCase()
					.replace(/\.0+$/, ''),
				expression,
			).toBe(expected.toLowerCase());
		}
	});

	it('accepts exactly 4,096 array elements and refuses more before evaluating', async () => {
		const fill = (n: number) =>
			`Function Go() As Variant\nDim a(1 To ${n}) As Variant\nDim i As Long\nFor i = 1 To ${n}\na(i) = 1\nNext\nGo = WorksheetFunction.SumProduct(a)\nEnd Function`;
		const ok = await run(fill(4096));
		expect(ok.result).toMatchObject({ ok: true, value: { v: 4096 } });
		const tooMany = await run(fill(4097));
		expect(tooMany.result).toMatchObject({ ok: false, error: { number: 1004 } });
		expect(tooMany.evaluations()).toBe(0);
	});

	it.each([
		'WorksheetFunction.SumProduct(Range("A1:A4097"))',
		'WorksheetFunction.Round(Null, 1)',
		'WorksheetFunction.Concat(Columns(1))',
	])('bounds %s before evaluating', async (expression) => {
		const { result, evaluations } = await run(go(expression));
		expect(result).toMatchObject({ ok: false });
		expect(evaluations()).toBe(0);
	});

	it('raises 438 without a host evaluator and for a function Excel does not offer', async () => {
		const { objects, bindings } = (() => {
			const o = new VbaHostObjects();
			const b = excelVbaHost({
				extras: excelHostExtras,
				name: () => 'Book.xlsm',
				activeSheet: () => 0,
				readOnly: () => false,
				sheets: () => [{ name: 'Data', read: () => null, write: () => undefined }],
			})(o);
			return { objects: o, bindings: b };
		})();
		const runner = new VbaRunner({ start: channel, objects });
		try {
			await runner.load({
				...bindings,
				modules: [
					{ name: 'Main', kind: 'standard', source: go('WorksheetFunction.Round(1.5, 0)') },
				],
			});
			expect(await runner.run('Main.Go')).toMatchObject({ ok: false, error: { number: 438 } });
		} finally {
			runner.dispose();
		}
		expect((await run(go('WorksheetFunction.Indirect("A1")'))).result).toMatchObject({
			ok: false,
			error: { number: 438 },
		});
	});

	it('returns an error value from Application and raises from WorksheetFunction', async () => {
		const app = await run(go('IsError(Application.Round("a", 1))'));
		expect(app.result).toMatchObject({ ok: true, value: { v: true } });
		const sheetFunction = await run(go('WorksheetFunction.Round("a", 1)'));
		expect(sheetFunction.result).toMatchObject({ ok: false, error: { number: 1004 } });
	});
});
