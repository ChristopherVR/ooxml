import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const VISIO = new URL('src/core/dist/visio/index.mjs', ROOT);
const OPC = new URL('src/core/dist/opc/index.mjs', ROOT);
const FIXTURE = 'samples/visio/platform-architecture.vsdx';
const FIXTURE_SHA256 = 'b4bcda40f5d3db3ea1176caef997e7dedaf3f7461f25b5f92491f0a46aef544d';
const NOW = new Date('2000-01-01T12:00:00Z');
const PAGE = '1';
const PART = 'visio/pages/page2.xml';
const SHAPE = '3';
const LABELS = [
	'Application subnet',
	'Application subnet (reviewed)',
	'Application subnet (approved & live)',
];
const PAGES = [
	{ id: '0', name: 'Logical architecture', shapes: 48, connectors: 40 },
	{ id: PAGE, name: 'Deployment network', shapes: 61, connectors: 34 },
	{ id: '2', name: 'Title block', shapes: 13, connectors: 0 },
];
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
const diagnostics = ({ diagnostics }) => diagnostics.map(({ code }) => code);

export function assertDrawing(drawing, expected) {
	assert.deepEqual(
		drawing.pages.map(({ id, name, shapes, connectors }) => ({
			id,
			name,
			shapes: shapes.length,
			connectors: connectors.length,
		})),
		PAGES,
		'Drawing pages, top-level shapes or connectors changed',
	);
	assert.deepEqual(diagnostics(drawing), ['cached-values-only']);
	const edited = drawing.pages[1].shapes.find(({ id }) => id === SHAPE);
	assert.equal(edited?.text?.plainText, expected, 'The target label did not round-trip');
}

export function verifySavedParts(before, after, changedParts, part = PART) {
	assert.deepEqual(changedParts, [part], 'The edit must only write the target page');
	assert.ok(after, 'The exported bytes must be a valid ZIP package');
	assert.deepEqual(after.order, before.order, 'ZIP parts or their order changed');
	let retainedCompressedBytes = 0;
	for (const [name, old] of before.entries) {
		const entry = after.entries.get(name);
		assert.ok(entry, 'A ZIP part is missing: ' + name);
		if (name === part) {
			assert.notEqual(entry.crc, old.crc, 'The edited page bytes did not change');
			continue;
		}
		assert.equal(entry.crc, old.crc, 'Checksum changed: ' + name);
		assert.equal(entry.method, old.method, 'Compression method changed: ' + name);
		assert.equal(entry.uncompressedSize, old.uncompressedSize, 'Part size changed: ' + name);
		assert.equal(
			Buffer.compare(entry.compressedData, old.compressedData),
			0,
			'Payload changed: ' + name,
		);
		retainedCompressedBytes += entry.compressedSize;
	}
	return { retainedParts: before.order.length - 1, retainedCompressedBytes };
}

async function benchmark({ parseVsdx, editVsdx }, index, file, runs) {
	const measurements = {
		open: [],
		firstEditAndSave: [],
		firstReopen: [],
		repeatEditAndSave: [],
		repeatReopen: [],
	};
	const original = index(file);
	assert.ok(original?.entries.has(PART), 'Expected the deployment page in the benchmark package');
	const saves = {};
	for (let sample = 0; sample <= runs; sample++) {
		const measure = (name, operation) =>
			time(operation, sample === 0 ? undefined : measurements[name]);
		const drawing = await measure('open', () => parseVsdx(file));
		assertDrawing(drawing, LABELS[0]);
		// As in the edit worker, the first save reopens into an empty document-level cache.
		const documentCache = {};
		let input = file;
		let before = original;
		for (const [step, stage] of ['first', 'repeat'].entries()) {
			const text = LABELS[step + 1];
			const result = await measure(stage + 'EditAndSave', () =>
				editVsdx(input, [{ type: 'replace-plain-text', pageId: PAGE, shapeId: SHAPE, text }], {
					now: NOW,
				}),
			);
			const cached = documentCache.entry;
			const reopened = await measure(stage + 'Reopen', () =>
				parseVsdx(result.bytes, { documentCache }),
			);
			assertDrawing(reopened, text);
			assert.ok(documentCache.entry, 'The reopened drawing did not populate the cache');
			assert.deepEqual(reopened.pages[0], drawing.pages[0], 'An unrelated foreground page changed');
			assert.deepEqual(reopened.pages[2], drawing.pages[2], 'The background page changed');
			if (step) {
				assert.equal(
					documentCache.entry,
					cached,
					'The second reopen did not reuse the document cache',
				);
				assert.deepEqual(
					reopened,
					await parseVsdx(result.bytes),
					'The cached reopen differs from a full read',
				);
			}
			const after = index(result.bytes);
			const work = verifySavedParts(before, after, result.changedParts);
			const fingerprint = {
				bytes: result.bytes.byteLength,
				sha256: sha256(result.bytes),
				diagnostics: diagnostics(result),
				...work,
			};
			assert.deepEqual(fingerprint.diagnostics, ['edit-caches-not-recalculated']);
			if (saves[stage])
				assert.deepEqual(fingerprint, saves[stage], 'Saved drawing changed across samples');
			saves[stage] = fingerprint;
			input = result.bytes;
			before = after;
		}
	}
	return { runs, warmups: 1, saves, timing: summarizeTimings(measurements) };
}

export function readArchitectureFixture() {
	const input = readFileSync(new URL(FIXTURE, ROOT));
	assert.equal(sha256(input), FIXTURE_SHA256, 'The benchmark fixture changed');
	return {
		input,
		info: { path: FIXTURE, bytes: input.byteLength, sha256: FIXTURE_SHA256, pages: PAGES },
	};
}

async function main() {
	const { values } = parseArgs({ options: { runs: { type: 'string', default: '5' } } });
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 50)
		throw new RangeError('--runs must be an integer between 1 and 50');
	const { input, info: fixture } = readArchitectureFixture();
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	const { indexZipArchive } = await import(OPC.href);
	const result = await benchmark(await import(VISIO.href), indexZipArchive, input, runs);
	console.log(
		JSON.stringify(
			{
				benchmark: 'visio-architecture-review-v1',
				revision,
				metadata: {
					node: process.version,
					zlib: process.versions.zlib,
					platform: process.platform,
					osRelease: release(),
					arch: process.arch,
					cpu: cpus()[0]?.model,
					logicalCpus: availableParallelism(),
					lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
					visioEntrySha256: sha256(readFileSync(VISIO)),
					opcEntrySha256: sha256(readFileSync(OPC)),
				},
				fixture,
				...result,
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
