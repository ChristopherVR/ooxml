import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const XLSX = new URL('src/core/dist/xlsx/index.mjs', ROOT);
const NOW = new Date('2000-01-01T12:00:00Z');
const FIELDS = ['Region', 'Quarter', 'Units', 'Shipment'];
const REGIONS = Array.from({ length: 8 }, (_, i) => 'Region ' + (i + 1));
const QUARTERS = ['Q1', 'Q2', 'Q3', 'Q4'];
const SHEETS = ['Data', 'Sales', 'Readme'];
const PIVOT = 'ShipmentsPivot';
const sha256 = (value) => createHash('sha256').update(value).digest('hex');
const sum = (values) => values.reduce((total, units) => total + units, 0);

export function shipmentRows(count) {
	return Array.from({ length: count }, (_, i) => [
		REGIONS[i % REGIONS.length],
		QUARTERS[Math.floor(i / REGIONS.length) % QUARTERS.length],
		1 + ((i * 17) % 23),
		100001 + i,
	]);
}

export function expectedGrid(records) {
	const groups = new Map(REGIONS.map((name) => [name, [0, 0, 0, 0]]));
	for (const [region, quarter, units] of records)
		groups.get(region)[QUARTERS.indexOf(quarter)] += units;
	const totals = QUARTERS.map((_, i) => sum([...groups.values()].map((values) => values[i])));
	return [
		['Sum of Units', 'Quarter', null, null, null, null],
		['Region', ...QUARTERS, 'Grand Total'],
		...[...groups].map(([name, values]) => [name, ...values, sum(values)]),
		['Grand Total', ...totals, sum(totals)],
	];
}

export function verifyPivot(engine, book, records) {
	assert.deepEqual(
		book.sheets.map(({ name }) => name),
		SHEETS,
	);
	assert.deepEqual(book.warnings, []);
	const [source, summary, readme] = book.sheets;
	assert.equal(engine.getCell(readme, 0, 0)?.value, 'Quarterly shipment report');
	assert.deepEqual(
		FIELDS.map((_, col) => engine.getCell(source, 0, col)?.value),
		FIELDS,
	);
	assert.equal(source.rows.size, records.length + 1);
	for (const [i, expected] of records.entries()) {
		const sourceRow = FIELDS.map((_, col) => engine.getCell(source, i + 1, col)?.value);
		assert.deepEqual(sourceRow, expected, 'Unexpected worksheet source row ' + (i + 2));
	}
	assert.equal(summary.pivotTables?.length, 1);
	const [pivot] = summary.pivotTables;
	assert.equal(pivot.name, PIVOT);
	assert.equal(pivot.source, 'Data!A1:D' + (records.length + 1));
	assert.deepEqual(pivot.fields, FIELDS);
	assert.deepEqual(pivot.records, records, 'Pivot cache did not match the source records');
	const expected = expectedGrid(records);
	assert.deepEqual(pivot.location, {
		start: { row: 0, col: 0 },
		end: { row: expected.length - 1, col: expected[0].length - 1 },
	});
	const actual = expected.map((row, r) =>
		row.map((_, col) => engine.getCell(summary, r, col)?.value ?? null),
	);
	assert.deepEqual(
		actual,
		expected,
		'Saved worksheet cells do not agree with independently summed totals',
	);
	return {
		sourceRecords: pivot.records.length,
		cacheValues: pivot.records.length * pivot.fields.length,
		reportCells: actual.length * actual[0].length,
		totalUnits: actual.at(-1).at(-1),
		cacheSha256: sha256(JSON.stringify(pivot.records)),
		reportSha256: sha256(JSON.stringify(actual)),
	};
}

async function fixture(engine, records) {
	const book = engine.createWorkbook({ sheets: SHEETS });
	const [source, , readme] = book.sheets;
	engine.putCell(readme, 0, 0, { value: 'Quarterly shipment report' });
	for (const [row, values] of [FIELDS, ...records].entries())
		for (const [col, value] of values.entries()) engine.putCell(source, row, col, { value });
	engine.createEditSession(book).createPivotTable(
		1,
		{ row: 0, col: 0 },
		{
			name: PIVOT,
			source: 'Data!A1:D' + (records.length + 1),
			rowField: 'Region',
			columnField: 'Quarter',
			valueField: 'Units',
		},
	);
	verifyPivot(engine, book, records);
	return engine.saveXlsx(book, { now: NOW });
}

function changeShipment(engine, book, [region, quarter, units]) {
	const edit = engine.createEditSession(book);
	for (const [col, value] of [region, quarter, units].entries())
		edit.setCellInput(0, 1, col, String(value));
	return edit;
}

async function countSourceRowLookups(engine, seed, changed) {
	const book = await engine.loadXlsx(seed);
	const edit = changeShipment(engine, book, changed[0]);
	const [source] = book.sheets;
	const rows = source.rows;
	let calls = 0;
	const keys = new Set();
	class CountedRows extends Map {
		get(row) {
			calls++;
			keys.add(row);
			return super.get(row);
		}
	}
	source.rows = new CountedRows(rows);
	try {
		edit.refreshPivotTable(1, PIVOT);
	} finally {
		source.rows = rows;
	}
	verifyPivot(engine, book, changed);
	return { calls, distinctRowKeys: keys.size };
}

async function benchmark(engine, count, runs) {
	const records = shipmentRows(count);
	const changed = [[REGIONS[2], QUARTERS[1], 41, records[0][3]], ...records.slice(1)];
	const seed = await fixture(engine, records);
	const samples = () => ({ open: [], refresh: [], save: [], reopen: [] });
	const first = samples();
	const warm = samples();
	let evidence;
	for (let pass = 0; pass <= runs; pass++) {
		const measures = pass ? warm : first;
		const book = await time(() => engine.loadXlsx(seed), measures.open);
		verifyPivot(engine, book, records);
		const edit = changeShipment(engine, book, changed[0]);
		await time(() => edit.refreshPivotTable(1, PIVOT), measures.refresh);

		const refreshed = verifyPivot(engine, book, changed);
		const output = await time(() => engine.saveXlsx(book, { now: NOW }), measures.save);
		const reopened = await time(() => engine.loadXlsx(output), measures.reopen);
		assert.deepEqual(verifyPivot(engine, reopened, changed), refreshed);
		const proof = { ...refreshed, savedBytes: output.length, savedSha256: sha256(output) };
		if (evidence) assert.deepEqual(proof, evidence, 'Pivot refresh was not repeatable');
		evidence = proof;
	}
	return {
		fixtureSha256: sha256(seed),
		sourceRowGetCalls: await countSourceRowLookups(engine, seed, changed),
		firstPasses: 1,
		warmRuns: runs,
		evidence,
		timing: { firstPass: summarizeTimings(first), warm: summarizeTimings(warm) },
	};
}

async function main() {
	const { values } = parseArgs({
		options: {
			fixture: { type: 'string', default: 'large' },
			runs: { type: 'string', default: '5' },
		},
	});
	const count = new Map([
		['small', 96],
		['large', 8192],
	]).get(values.fixture);
	if (!count) throw new RangeError('--fixture must be small or large');
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 20)
		throw new RangeError('--runs must be an integer between 1 and 20');
	const engine = await import(XLSX.href);
	console.log(
		JSON.stringify(
			{
				benchmark: 'xlsx-pivot-refresh-v1',
				revision: execFileSync('git', ['rev-parse', 'HEAD'], {
					cwd: ROOT,
					encoding: 'utf8',
				}).trim(),
				metadata: {
					node: process.version,
					platform: process.platform,
					osRelease: release(),
					arch: process.arch,
					cpu: cpus()[0]?.model.trim(),
					logicalCpus: availableParallelism(),
					lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
					xlsxEntrySha256: sha256(readFileSync(XLSX)),
				},
				...(await benchmark(engine, count, runs)),
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
