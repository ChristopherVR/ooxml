import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const ENTRY = new URL('src/core/dist/xlsx/index.mjs', ROOT);
const PATH = 'samples/xlsx/financial-model.xlsx';
const INPUT_SHA256 = 'fd91805e3285e8f6619a51c3dcec2e1ce9a75660c81231a1147241328b4563df';
const SAVE_DATE = new Date('2000-01-01T12:00:00.000Z');
const SHEETS = [
	'Cover',
	'Assumptions',
	'Revenue',
	'Costs',
	'Income statement',
	'Balance sheet',
	'Cash flow',
	'Dashboard',
];
const FORMULAS = 743;
const YEARS = ['E', 'F', 'G', 'H', 'I'];
const METRICS = [
	{ key: 'openings', sheet: 'Assumptions', row: 18, columns: YEARS, unit: 'integer' },
	{ key: 'revenue', sheet: 'Revenue', row: 25, columns: ['G', 'J', 'M', 'P', 'S'] },
	{ key: 'packaging', sheet: 'Costs', row: 10, columns: YEARS },
	{ key: 'earnings', sheet: 'Income statement', row: 31, columns: YEARS },
	{ key: 'assets', sheet: 'Balance sheet', row: 14, columns: YEARS },
	{ key: 'balanceCheck', sheet: 'Balance sheet', row: 27, columns: YEARS },
	{ key: 'cash', sheet: 'Cash flow', row: 30, columns: YEARS },
	{ key: 'ebitda', sheet: 'Dashboard', row: 17, columns: YEARS },
];

// Excel 16.0.20625, CalculateFull for each D8 value on the pinned sample with links disabled.
// Dollar amounts are represented as integer cents; bakery openings are integer counts.
const NATIVE = new Map([
	[
		'Base',
		{
			openings: [1, 2, 2, 2, 2],
			revenue: [2811864754, 3265142654, 3818567089, 4414419039, 5054960716],
			packaging: [95603402, 111014850, 129831281, 150090247, 171868664],
			earnings: [288384848, 356999762, 456319688, 576817446, 705937178],
			assets: [1289502461, 1589150978, 1790857146, 2054072927, 2382878439],
			balanceCheck: [0, 0, 0, 0, 0],
			cash: [346538729, 454861853, 661569913, 999271241, 1412606592],
			ebitda: [533544511, 667801292, 829327897, 1003862812, 1190863378],
		},
	],
	[
		'Expansion',
		{
			openings: [2, 3, 3, 4, 4],
			revenue: [2942601311, 3637731237, 4473684971, 5503424748, 6699449297],
			packaging: [100048445, 123682862, 152105289, 187116441, 227781276],
			earnings: [305862500, 425029530, 588778097, 810760337, 1071323359],
			assets: [1301866717, 1641461330, 1916152149, 2306279823, 2830871243],
			balanceCheck: [0, 0, 0, 0, 0],
			cash: [319498918, 430210752, 674547829, 1067212069, 1609070238],
			ebitda: [562020211, 768694964, 1021392553, 1341865441, 1715195559],
		},
	],
	[
		'Cautious',
		{
			openings: [1, 1, 1, 1, 1],
			revenue: [2748535972, 3025467175, 3330229790, 3658430456, 4005009663],
			packaging: [93450223, 102865884, 113227813, 124386635, 136170329],
			earnings: [252839057, 269492563, 304168640, 360386933, 417095066],
			assets: [1271261655, 1523532631, 1643640975, 1792164844, 1969807945],
			balanceCheck: [0, 0, 0, 0, 0],
			cash: [329209545, 430782440, 594447798, 853463546, 1148747726],
			ebitda: [486662908, 546879983, 617244302, 700627994, 785262725],
		},
	],
]);
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

export function verifyScenario(readCell, scenario) {
	const expected = NATIVE.get(scenario);
	assert.ok(expected, `Unknown finance scenario: ${scenario}`);
	assert.equal(readCell('Assumptions', 'D8')?.value, scenario, 'The scenario input changed');
	const projection = {};
	for (const { key, sheet, row, columns, unit } of METRICS) {
		projection[key] = columns.map((col, i) => {
			const address = `${col}${row}`;
			const cell = readCell(sheet, address);
			const label = `${scenario}: ${sheet}!${address}`;
			assert.ok(cell?.formula, `Missing formula at ${label}`);
			assert.ok(Number.isFinite(cell.value), `Missing numeric result at ${label}`);
			const value = unit === 'integer' ? cell.value : Math.round(cell.value * 100);
			assert.equal(value, expected[key][i], `Excel reference mismatch at ${label}`);
			return value;
		});
	}
	return { cells: METRICS.length * YEARS.length, sha256: sha256(JSON.stringify(projection)) };
}

function verifyBook(engine, workbook, scenario) {
	assert.deepEqual(
		workbook.sheets.map((sheet) => sheet.name),
		SHEETS,
		'Sheet names or order changed',
	);
	assert.deepEqual(workbook.warnings, [], 'The model emitted warnings');
	return verifyScenario((name, address) => {
		const { row, col } = engine.parseAddress(address);
		const sheet = workbook.sheets[SHEETS.indexOf(name)];
		return engine.getCell(sheet, row, col);
	}, scenario);
}

function formulaFingerprint(workbook) {
	const observed = [];
	for (const sheet of workbook.sheets) {
		const entries = [];
		for (const [row, cells] of sheet.rows)
			for (const [col, cell] of cells) if (cell.formula) entries.push([row, col, cell.formula]);
		entries.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
		for (const [row, col, formula] of entries) observed.push([sheet.name, row, col, formula]);
	}
	assert.equal(observed.length, FORMULAS, 'The number of workbook formulas changed');
	return sha256(JSON.stringify(observed));
}

function measurements() {
	return { open: [], createSession: [], firstSwitch: [], nextSwitch: [], save: [], undo: [] };
}

async function benchmark(engine, input, runs) {
	const first = measurements();
	const warm = measurements();
	const { row, col } = engine.parseAddress('D8');
	const assumption = SHEETS.indexOf('Assumptions');
	let output;
	for (let pass = 0; pass <= runs; pass++) {
		const timings = pass === 0 ? first : warm;
		const workbook = await time(() => engine.loadXlsx(input), timings.open);
		const base = verifyBook(engine, workbook, 'Base');
		const formulaSha256 = formulaFingerprint(workbook);
		const session = await time(() => engine.createEditSession(workbook), timings.createSession);
		await time(() => session.setCellInput(assumption, row, col, 'Expansion'), timings.firstSwitch);
		const expansion = verifyBook(engine, workbook, 'Expansion');
		await time(() => session.setCellInput(assumption, row, col, 'Cautious'), timings.nextSwitch);
		const cautious = verifyBook(engine, workbook, 'Cautious');
		const saved = await time(() => engine.saveXlsx(workbook, { now: SAVE_DATE }), timings.save);
		const reopened = await engine.loadXlsx(saved);
		assert.deepEqual(
			verifyBook(engine, reopened, 'Cautious'),
			cautious,
			'Saved formula caches changed',
		);
		assert.equal(
			formulaFingerprint(reopened),
			formulaSha256,
			'A saved formula was changed or lost',
		);
		assert.equal(
			await time(() => session.undo(), timings.undo),
			true,
			'The scenario edit was not undone',
		);
		assert.deepEqual(
			verifyBook(engine, workbook, 'Expansion'),
			expansion,
			'Undo did not restore the prior scenario',
		);
		const verified = {
			observationsPerStage: base.cells,
			formulas: FORMULAS,
			formulaSha256,
			scenarios: { Base: base.sha256, Expansion: expansion.sha256, Cautious: cautious.sha256 },
			savedBytes: saved.byteLength,
			savedSha256: sha256(saved),
		};
		if (output) assert.deepEqual(verified, output, 'Outputs changed across repeated runs');
		output = verified;
	}
	return {
		firstPasses: 1,
		warmRuns: runs,
		output,
		timing: { firstPass: summarizeTimings(first), warm: summarizeTimings(warm) },
	};
}

async function main() {
	const { values } = parseArgs({ options: { runs: { type: 'string', default: '5' } } });
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 30)
		throw new RangeError('--runs must be an integer between 1 and 30');
	const input = readFileSync(new URL(PATH, ROOT));
	assert.equal(sha256(input), INPUT_SHA256, 'The financial model fixture changed');
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	console.log(
		JSON.stringify(
			{
				benchmark: 'xlsx-financial-scenarios-v1',
				revision,
				metadata: {
					node: process.version,
					platform: process.platform,
					osRelease: release(),
					arch: process.arch,
					cpu: cpus()[0]?.model.trim(),
					logicalCpus: availableParallelism(),
					lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
					entrySha256: sha256(readFileSync(ENTRY)),
				},
				fixture: {
					path: PATH,
					sha256: INPUT_SHA256,
					bytes: input.byteLength,
					nativeExcel: '16.0.20625',
				},
				...(await benchmark(await import(ENTRY.href), input, runs)),
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
