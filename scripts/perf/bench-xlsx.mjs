import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';

const ROOT = new URL('../../', import.meta.url);
const ENTRY = new URL('src/core/dist/xlsx/index.mjs', ROOT);
const NOW = new Date('2000-01-01T12:00:00Z');
const COLUMNS = [
	'Order',
	'Product',
	'Region',
	'Customer',
	'Channel',
	'Quantity',
	'Unit price',
	'Discount',
	'Tax',
	'Freight',
	'Paid',
	'Quarter',
];
const REGIONS = ['North', 'South', 'East', 'West'];
const CHANNELS = ['Online', 'Partner', 'In store'];
const NOTES = ['Pending review', 'Reviewed', 'Approved'];
const NAMES = ['Orders', 'Review'];
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

function orderValue(row, column) {
	if (row === 0) return COLUMNS[column];
	switch (column) {
		case 0:
			return row + 100_000;
		case 1:
			return `SKU-${row % 97}`;
		case 2:
			return REGIONS[row % REGIONS.length];
		case 3:
			return `Customer ${row} & Co.`;
		case 4:
			return CHANNELS[row % CHANNELS.length];
		case 5:
			return (row % 24) + 1;
		case 6:
			return 10 + ((row * 17) % 800) / 4;
		case 7:
			return (row % 4) / 8;
		case 8:
			return (row % 17) / 2;
		case 9:
			return ((row * 13) % 320) / 4;
		case 10:
			return row % 7 !== 0;
		case 11:
			return `Q${(row % 4) + 1}`;
		default:
			throw new RangeError(`Unexpected column ${column}`);
	}
}

function visitExpected(rows, review, visit) {
	for (let row = 0; row <= rows; row++)
		for (let col = 0; col < COLUMNS.length; col++) visit(0, row, col, orderValue(row, col));
	visit(1, 0, 0, 'Review status');
	visit(1, 0, 1, NOTES[review]);
}

export function assertWorkbook(workbook, rows, review) {
	assert.deepEqual(
		workbook.sheets.map((sheet) => sheet.name),
		NAMES,
	);
	assert.equal(workbook.sheets[0].rows.size, rows + 1);
	assert.equal(workbook.sheets[1].rows.size, 1);
	assert.equal(workbook.sheets[1].rows.get(0)?.size, 2);
	assert.deepEqual(workbook.warnings, []);
	for (const row of workbook.sheets[0].rows.values()) assert.equal(row.size, COLUMNS.length);
	visitExpected(rows, review, (sheet, row, col, value) => {
		const actual = workbook.sheets[sheet].rows.get(row)?.get(col)?.value;
		if (actual !== value)
			assert.equal(actual, value, `${NAMES[sheet]} row ${row + 1} column ${col + 1}`);
	});
}

export function summarize(samples) {
	const sorted = [...samples].sort((a, b) => a - b);
	if (!sorted.length) throw new RangeError('Expected at least one timing sample');
	const round = (value) => Number(value.toFixed(2));
	return {
		median: round(
			(sorted[Math.floor((sorted.length - 1) / 2)] + sorted[Math.floor(sorted.length / 2)]) / 2,
		),
		min: round(sorted[0]),
		max: round(sorted.at(-1)),
	};
}

async function time(operation, samples) {
	if (!samples) return await operation();
	const cpuStart = process.cpuUsage();
	const start = performance.now();
	const result = await operation();
	const wallMs = performance.now() - start;
	const cpu = process.cpuUsage(cpuStart);
	samples.push({ wallMs, cpuMs: (cpu.user + cpu.system) / 1000 });
	return result;
}

export async function benchmarkXlsx(engine, { rows, runs }) {
	const { createWorkbook, createEditSession, loadXlsx, putCell, saveXlsx } = engine;
	const input = createWorkbook({ sheets: NAMES });
	visitExpected(rows, 0, (sheet, row, col, value) =>
		putCell(input.sheets[sheet], row, col, { value }),
	);
	const save = (workbook) => saveXlsx(workbook, { now: NOW });
	const fixture = await save(input);
	const measurements = { load: [], firstEditAndSave: [], repeatEditAndSave: [] };
	const saves = {};
	for (let run = 0; run <= runs; run++) {
		const measure = (name, operation) =>
			time(operation, run === 0 ? undefined : measurements[name]);
		const workbook = await measure('load', () => loadXlsx(fixture));
		assertWorkbook(workbook, rows, 0);
		const session = createEditSession(workbook);
		for (const [index, name] of ['firstEditAndSave', 'repeatEditAndSave'].entries()) {
			const review = index + 1;
			const bytes = await measure(name, async () => {
				session.setCellInput(1, 0, 1, NOTES[review]);
				return await save(workbook);
			});
			assertWorkbook(await loadXlsx(bytes), rows, review);
			const fingerprint = { bytes: bytes.byteLength, sha256: sha256(bytes) };
			if (saves[name])
				assert.deepEqual(fingerprint, saves[name], `${name} output changed across runs`);
			saves[name] = fingerprint;
		}
	}
	const timing = Object.fromEntries(
		Object.entries(measurements).map(([name, samples]) => [
			name,
			{
				wallMs: summarize(samples.map((sample) => sample.wallMs)),
				cpuMs: summarize(samples.map((sample) => sample.cpuMs)),
			},
		]),
	);
	return {
		runs,
		warmups: 1,
		fixture: {
			dataRows: rows,
			columns: COLUMNS.length,
			cells: (rows + 1) * COLUMNS.length + 2,
			bytes: fixture.byteLength,
			sha256: sha256(fixture),
		},
		saves,
		timing,
	};
}

function count(value, maximum, name) {
	const parsed = Number(value);
	if (!/^[1-9]\d*$/u.test(value) || !Number.isSafeInteger(parsed) || parsed > maximum)
		throw new RangeError(`${name} must be an integer between 1 and ${maximum}`);
	return parsed;
}

async function main() {
	const { values } = parseArgs({
		options: {
			runs: { type: 'string', default: '5' },
			rows: { type: 'string', default: '5000' },
		},
	});
	const runs = count(values.runs, 50, '--runs');
	const rows = count(values.rows, 8000, '--rows');
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	const result = await benchmarkXlsx(await import(ENTRY.href), { rows, runs });
	console.log(
		JSON.stringify(
			{
				benchmark: 'xlsx-order-review-v1',
				revision,
				metadata: {
					node: process.version,
					platform: process.platform,
					osRelease: release(),
					arch: process.arch,
					logicalCpus: availableParallelism(),
					lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
					entrySha256: sha256(readFileSync(ENTRY)),
				},
				...result,
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
