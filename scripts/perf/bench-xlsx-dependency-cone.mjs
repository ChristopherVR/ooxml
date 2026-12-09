import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarizeTimings, time } from './benchmark-timing.mjs';

// Time the public edit and undo path on each loaded sheet, excluding verification and fixture generation.
// firstPass follows fixture creation; each firstEdit targets a fresh workbook, not a cold process.
const ROOT = new URL('../../', import.meta.url);
const ENTRY = new URL('src/core/dist/xlsx/index.mjs', ROOT);
const SHEETS = ['Inputs', 'Orders', 'Summary'];
const FIXTURE_DATE = new Date('2000-01-01T12:00:00.000Z');
const FIRST_RATE = 31;
const NEXT_RATE = 37;

const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
const baseRate = (group) => 7 + (group % 13);
const quantity = (row) => 1 + (row % 9);
const editedGroup = (groups) => Math.floor(groups / 2);

export function count(value, name, min, max) {
	const number = Number(value);
	if (!/^[1-9]\d*$/u.test(value) || !Number.isSafeInteger(number) || number < min || number > max) {
		throw new RangeError(name + ' must be an integer from ' + min + ' through ' + max);
	}
	return number;
}

export async function createDependencyFixture(engine, { groups, rowsPerGroup }) {
	const book = engine.createWorkbook({ sheets: SHEETS });
	const [inputs, orders, summary] = book.sheets;
	const addFormula = (sheet, row, col, formula) =>
		engine.putCell(sheet, row, col, { formula, value: null });
	for (let group = 0; group < groups; group++) {
		engine.putCell(inputs, group, 0, { value: baseRate(group) });
		const from = group * rowsPerGroup;
		const to = from + rowsPerGroup;
		for (let row = from; row < to; row++) {
			const r = row + 1;
			engine.putCell(orders, row, 0, { value: quantity(row) });
			addFormula(orders, row, 1, 'A' + r + '*Inputs!$A$' + (group + 1));
			addFormula(orders, row, 2, 'B' + r + '-2*A' + r);
			addFormula(orders, row, 3, 'A' + r + '+10');
		}
		addFormula(summary, group, 0, 'SUM(Orders!C' + (from + 1) + ':C' + to + ')');
	}
	addFormula(summary, groups, 0, 'SUM(A1:A' + groups + ')');
	engine.createEditSession(book).calculateNow({ full: true });
	verifyDependencyModel(book, { groups, rowsPerGroup });
	return engine.saveXlsx(book, { now: FIXTURE_DATE });
}

export function verifyDependencyModel(book, { groups, rowsPerGroup }, editedRate) {
	assert.deepEqual(
		book.sheets.map(({ name }) => name),
		SHEETS,
	);
	assert.deepEqual(book.warnings, [], 'Recalculation emitted warnings');
	const [inputs, orders, summary] = book.sheets;
	assert.deepEqual(
		book.sheets.map(({ rows }) => rows.size),
		[groups, groups * rowsPerGroup, groups + 1],
	);
	const observed = [];
	const visitRow = (sheet, row, values, formulas = []) => {
		assert.equal(sheet.rows.get(row)?.size, values.length, sheet.name + ' row ' + (row + 1));
		for (const [col, expected] of values.entries()) {
			const cell = sheet.rows.get(row)?.get(col);
			const label = sheet.name + ' row ' + (row + 1) + ' column ' + (col + 1);
			assert.equal(cell?.value, expected, label);
			assert.equal(Boolean(cell?.formula), formulas.includes(col), label + ' formula shape');
			observed.push([cell.value, cell.formula ?? null]);
		}
	};
	let grand = 0;
	for (let group = 0; group < groups; group++) {
		const price =
			group === editedGroup(groups) && editedRate !== undefined ? editedRate : baseRate(group);
		visitRow(inputs, group, [price]);
		let net = 0;
		for (let entry = 0; entry < rowsPerGroup; entry++) {
			const row = group * rowsPerGroup + entry;
			const units = quantity(row);
			const netLine = units * (price - 2);
			visitRow(orders, row, [units, units * price, netLine, units + 10], [1, 2, 3]);
			net += netLine;
		}
		visitRow(summary, group, [net], [0]);
		grand += net;
	}
	visitRow(summary, groups, [grand], [0]);
	return {
		grand,
		checkedCells: observed.length,
		modelSha256: sha256(JSON.stringify(observed)),
		formulasSha256: sha256(JSON.stringify(observed.map(([, formula]) => formula))),
	};
}

const samples = () => ({ open: [], createSession: [], firstEdit: [], repeatEdit: [], undo: [] });

export async function benchmarkDependencies(engine, { groups, rowsPerGroup, runs }) {
	const layout = { groups, rowsPerGroup };
	const fixture = await createDependencyFixture(engine, layout);
	const first = samples();
	const warm = samples();
	let baseline;
	for (let run = 0; run <= runs; run++) {
		const timings = run === 0 ? first : warm;
		const book = await time(() => engine.loadXlsx(fixture), timings.open);
		const before = verifyDependencyModel(book, layout);
		const session = await time(() => engine.createEditSession(book), timings.createSession);
		const row = editedGroup(groups);
		await time(() => session.setCellInput(0, row, 0, String(FIRST_RATE)), timings.firstEdit);
		const firstEdit = verifyDependencyModel(book, layout, FIRST_RATE);
		await time(() => session.setCellInput(0, row, 0, String(NEXT_RATE)), timings.repeatEdit);
		const repeatEdit = verifyDependencyModel(book, layout, NEXT_RATE);
		assert.equal(await time(() => session.undo(), timings.undo), true);
		assert.deepEqual(
			verifyDependencyModel(book, layout, FIRST_RATE),
			firstEdit,
			'Undo changed caches or formulas',
		);
		assert.equal(firstEdit.formulasSha256, before.formulasSha256, 'First edit rewrote formulas');
		assert.equal(repeatEdit.formulasSha256, before.formulasSha256, 'Repeat edit rewrote formulas');
		const evidence = { before, firstEdit, repeatEdit };
		if (baseline) assert.deepEqual(evidence, baseline, 'Formula values changed across runs');
		baseline = evidence;
	}
	return {
		fixture: {
			...layout,
			rows: groups * rowsPerGroup,
			formulas: groups * (3 * rowsPerGroup + 1) + 1,
			expectedChangedFormulaValues: 2 * rowsPerGroup + 2,
			bytes: fixture.byteLength,
			sha256: sha256(fixture),
		},
		verified: baseline,
		runs,
		firstPass: summarizeTimings(first),
		warm: summarizeTimings(warm),
	};
}

async function main() {
	const { values } = parseArgs({
		options: {
			groups: { type: 'string', default: '64' },
			'rows-per-group': { type: 'string', default: '24' },
			runs: { type: 'string', default: '9' },
		},
	});
	const groups = count(values.groups, '--groups', 2, 128);
	const rowsPerGroup = count(values['rows-per-group'], '--rows-per-group', 1, 48);
	const runs = count(values.runs, '--runs', 1, 30);
	const report = await benchmarkDependencies(await import(ENTRY.href), {
		groups,
		rowsPerGroup,
		runs,
	});
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	console.log(
		JSON.stringify(
			{
				benchmark: 'xlsx-edit-dependency-cone-v1',
				revision,
				engineEntrySha256: sha256(readFileSync(ENTRY)),
				metadata: {
					node: process.version,
					platform: process.platform,
					osRelease: release(),
					arch: process.arch,
					cpuModel: cpus()[0]?.model,
					logicalCpuCount: availableParallelism(),
				},
				...report,
			},
			null,
			2,
		),
	);
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) await main();
