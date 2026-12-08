import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const CORE = new URL('src/core/dist/', ROOT);
const VBA = new URL('vba/index.mjs', CORE);
const OPC = new URL('opc/index.mjs', CORE);
const OPC_VBA = new URL('opc/vba.mjs', CORE);
const XML = new URL('xml/index.mjs', CORE);
const BOOK = 'src/core/vba/__fixtures__/vba-excel.xlsm';
const BOOK_SHA = '1da569f307434639d05eba4ec92780adc2b4f496a2e013486ddcfd365ebbb0ce';
const PROJECT_PART = 'xl/vbaProject.bin';
const MODULE = 'Module1';
const REVIEW_NOTE = "' Inventory review: sample records checked.";
const GENERATED_PROCEDURES = 24;
const WARMUPS = 2;
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

export function withReviewNote(code) {
	assert.ok(!code.includes(REVIEW_NOTE), 'The module already has the benchmark note');
	const separator = code.endsWith('\r\n') ? '' : '\r\n';
	return code + separator + REVIEW_NOTE + '\r\n';
}

function additionalModuleCode(moduleNumber) {
	return Array.from({ length: GENERATED_PROCEDURES }, (_, index) => {
		const name = `StockCount${index + 1}`;
		return [
			`Public Function ${name}() As Long`,
			`    ${name} = ${moduleNumber * 100 + index}`,
			'End Function',
		].join('\r\n');
	}).join('\r\n\r\n');
}

async function readProject(vba, bytes) {
	const read = await vba.readVbaProject(bytes);
	assert.equal(read.status, 'ok', 'Cannot read the benchmark workbook project');
	assert.equal(read.project.host, 'excel');
	assert.equal(read.project.locked, false);
	return read.project;
}

async function seedWorkbook(vba, bytes, count) {
	const project = await readProject(vba, bytes);
	const before = project.modules().length;
	for (let number = 1; number <= count; number++)
		project.addModule('standard', {
			name: `Inventory${number}`,
			code: additionalModuleCode(number),
		});
	assert.equal(project.modules().length, before + count);
	const saved = await vba.saveVbaProject(bytes, project);
	assert.ok(saved.changed, 'Could not save the prepared workbook');
	return saved.bytes;
}

function snapshot(project) {
	const modules = project.modules();
	return {
		modules,
		procedures: modules.map(({ name }) => project.procedures(name)),
		macros: project.macros(),
		references: project.references(),
	};
}

export function verifyProjectRoundTrip(original, reopened, code) {
	const expected = {
		...original,
		modules: original.modules.map((module) =>
			module.name === MODULE ? { ...module, code } : module,
		),
	};
	assert.deepEqual(reopened, expected, 'The project changed outside the intended module comment');
}

export function verifyPackageParts(before, after) {
	assert.deepEqual(after.order, before.order, 'Package part order changed');
	assert.ok(before.entries.has(PROJECT_PART), 'Missing the original VBA project part');
	assert.ok(after.entries.has(PROJECT_PART), 'Missing the saved VBA project part');
	let count = 0;
	for (const [name, old] of before.entries) {
		if (name === PROJECT_PART) continue;
		const current = after.entries.get(name);
		assert.ok(current, `Missing workbook part: ${name}`);
		assert.equal(current.method, old.method, `Compression method changed: ${name}`);
		assert.equal(current.crc, old.crc, `Checksum changed: ${name}`);
		assert.equal(
			Buffer.compare(current.compressedData, old.compressedData),
			0,
			`Compressed contents changed: ${name}`,
		);
		count++;
	}
	return count;
}

async function benchmark(vba, opc, bytes, count, runs) {
	const fixture = await seedWorkbook(vba, bytes, count);
	const seedArchive = opc.indexZipArchive(bytes);
	const beforeArchive = opc.indexZipArchive(fixture);
	assert.ok(seedArchive && beforeArchive, 'Expected ordinary ZIP workbooks');
	verifyPackageParts(seedArchive, beforeArchive);
	const stages = { readAndList: [], editAndSave: [], reopenAndList: [] };
	let output;
	for (let run = 0; run < WARMUPS + runs; run++) {
		const measure = (stage, operation) =>
			time(operation, run < WARMUPS ? undefined : stages[stage]);
		const read = async (input) => {
			const project = await readProject(vba, input);
			return { project, state: snapshot(project) };
		};
		const { project, state } = await measure('readAndList', () => read(fixture));
		const module = state.modules.find(({ name }) => name === MODULE);
		assert.ok(module, 'Missing the target standard module');
		let inventoryModules = 0;
		for (const [index, { name }] of state.modules.entries()) {
			if (!/^Inventory\d+$/u.test(name)) continue;
			inventoryModules++;
			assert.equal(state.procedures[index].length, GENERATED_PROCEDURES);
		}
		assert.equal(inventoryModules, count);
		const edited = withReviewNote(module.code);
		const saved = await measure('editAndSave', async () => {
			project.setModuleCode(MODULE, edited);
			return vba.saveVbaProject(fixture, project);
		});
		assert.ok(saved.changed);
		assert.deepEqual(
			saved.notices.map(({ code }) => code),
			['project-replaced'],
		);
		const { state: reopened } = await measure('reopenAndList', () => read(saved.bytes));
		verifyProjectRoundTrip(state, reopened, edited);
		const archive = opc.indexZipArchive(saved.bytes);
		assert.ok(archive, 'Could not index the saved workbook');
		const fingerprint = {
			savedBytes: saved.bytes.length,
			modules: reopened.modules.length,
			procedures: reopened.procedures.flat().length,
			preservedParts: verifyPackageParts(beforeArchive, archive),
			projectSha256: sha256(JSON.stringify(reopened)),
		};
		if (output) assert.deepEqual(fingerprint, output, 'Saved output varied between samples');
		output = fingerprint;
	}
	return {
		warmups: WARMUPS,
		runs,
		fixture: {
			addedModules: count,
			proceduresPerAddedModule: GENERATED_PROCEDURES,
			bytes: fixture.length,
			sha256: sha256(fixture),
		},
		output,
		timing: summarizeTimings(stages),
	};
}

function boundedCount(value, max, flag) {
	const parsed = Number(value);
	if (!/^[1-9]\d*$/u.test(value) || !Number.isSafeInteger(parsed) || parsed > max)
		throw new RangeError(`${flag} must be an integer between 1 and ${max}`);
	return parsed;
}

async function main() {
	const { values } = parseArgs({
		options: {
			modules: { type: 'string', default: '12' },
			runs: { type: 'string', default: '9' },
		},
	});
	const modules = boundedCount(values.modules, 32, '--modules');
	const runs = boundedCount(values.runs, 30, '--runs');
	const seed = readFileSync(new URL(BOOK, ROOT));
	assert.equal(sha256(seed), BOOK_SHA, 'The Office-authored seed workbook changed');
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	const [vba, opc] = await Promise.all([import(VBA.href), import(OPC.href)]);
	const result = await benchmark(vba, opc, seed, modules, runs);
	console.log(
		JSON.stringify(
			{
				benchmark: 'vba-excel-project-edit-v1',
				revision,
				metadata: {
					node: process.version,
					zlib: process.versions.zlib,
					platform: process.platform,
					osRelease: release(),
					arch: process.arch,
					cpu: cpus()[0]?.model.trim(),
					logicalCpus: availableParallelism(),
					lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
					entrySha256: {
						vba: sha256(readFileSync(VBA)),
						opc: sha256(readFileSync(OPC)),
						opcVba: sha256(readFileSync(OPC_VBA)),
						xml: sha256(readFileSync(XML)),
					},
				},
				seed: { path: BOOK, bytes: seed.length, sha256: BOOK_SHA },
				...result,
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
