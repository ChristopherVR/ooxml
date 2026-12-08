import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';

const ROOT = new URL('../../', import.meta.url);
const ENTRY = new URL('src/core/dist/opc/index.mjs', ROOT);
const DECK = 'src/core/pptx/__tests__/fixtures/e2e/36_Slides_Extra_Large_22_5_MB_578ce6bbf3.pptx';
const DECK_SHA256 = 'ddda91cd9fe88c5e34e0dbd154b088f4c0b6903300ca56eff0aa96979c0b564e';
const SLIDE = 'ppt/slides/slide1.xml';
const ORIGINAL = '<a:t>ROAD TRIP</a:t>';
const EDITED = '<a:t>TRIP REVIEW &amp; NOTES</a:t>';
const TEXT = new TextDecoder('utf-8', { fatal: true });
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

export function replaceTitle(source) {
	const [before, after, ...duplicates] = source.split(ORIGINAL);
	assert.ok(
		after !== undefined && duplicates.length === 0,
		'Expected exactly one slide title to edit',
	);
	return before + EDITED + after;
}

function readSlide(opc, archive) {
	const entry = archive.entries.get(SLIDE);
	assert.ok(entry, `Missing ${SLIDE}`);
	return TEXT.decode(opc.inflateZipEntry(entry, { verifyCrc: true }));
}

function reopen(opc, bytes) {
	const archive = opc.indexZipArchive(bytes);
	assert.ok(archive, 'Expected a readable ZIP archive');
	return archive;
}

export function verifySavedPackage(opc, before, saved, expectedSlide) {
	const after = reopen(opc, saved);
	assert.deepEqual(after.order, before.order, 'ZIP part order changed');
	assert.equal(readSlide(opc, after), expectedSlide, 'Edited slide did not round-trip');
	let unchangedParts = 0;
	let unchangedCompressedBytes = 0;
	for (const [name, old] of before.entries) {
		if (name === SLIDE) continue;
		const current = after.entries.get(name);
		assert.ok(current, `Missing part: ${name}`);
		assert.equal(current.method, old.method, `Compression method changed: ${name}`);
		assert.equal(current.crc, old.crc, `Checksum changed: ${name}`);
		assert.equal(current.uncompressedSize, old.uncompressedSize, `Part size changed: ${name}`);
		assert.equal(
			Buffer.compare(current.compressedData, old.compressedData),
			0,
			`Payload changed: ${name}`,
		);
		unchangedParts++;
		unchangedCompressedBytes += current.compressedSize;
	}
	return { unchangedParts, unchangedCompressedBytes };
}

function stats(samples) {
	const sorted = [...samples].sort((a, b) => a - b);
	const middle = Math.floor(sorted.length / 2);
	const round = (n) => Number(n.toFixed(2));
	return {
		median: round((sorted[middle] + sorted[Math.floor((sorted.length - 1) / 2)]) / 2),
		min: round(sorted[0]),
		max: round(sorted.at(-1)),
	};
}

function time(samples, operation) {
	if (!samples) return operation();
	const cpuStart = process.cpuUsage();
	const start = performance.now();
	const result = operation();
	const wallMs = performance.now() - start;
	const cpu = process.cpuUsage(cpuStart);
	samples.push({ wallMs, cpuMs: (cpu.user + cpu.system) / 1000 });
	return result;
}

function benchmark(opc, fixture, runs) {
	const timing = { indexAndReadSlide: [], editAndSave: [] };
	let fingerprint;
	for (let i = 0; i <= runs; i++) {
		const samples = i === 0 ? undefined : timing;
		const { base, slide } = time(samples?.indexAndReadSlide, () => {
			const base = reopen(opc, fixture);
			return { base, slide: readSlide(opc, base) };
		});
		const saved = time(samples?.editAndSave, () =>
			opc.writeZipIncrementalSync(base, new Map([[SLIDE, replaceTitle(slide)]])),
		);
		const work = verifySavedPackage(opc, base, saved, replaceTitle(slide));
		const output = { bytes: saved.byteLength, sha256: sha256(saved), ...work };
		if (fingerprint) assert.deepEqual(output, fingerprint, 'Saved package changed across runs');
		fingerprint = output;
	}
	return {
		runs,
		warmups: 1,
		save: fingerprint,
		timing: Object.fromEntries(
			Object.entries(timing).map(([stage, samples]) => [
				stage,
				{
					wallMs: stats(samples.map((x) => x.wallMs)),
					cpuMs: stats(samples.map((x) => x.cpuMs)),
				},
			]),
		),
	};
}

async function main() {
	const { values } = parseArgs({ options: { runs: { type: 'string', default: '5' } } });
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 50)
		throw new RangeError('--runs must be an integer between 1 and 50');
	const fixture = readFileSync(new URL(DECK, ROOT));
	assert.equal(sha256(fixture), DECK_SHA256, 'The benchmark fixture changed');
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	const result = benchmark(await import(ENTRY.href), fixture, runs);
	console.log(
		JSON.stringify(
			{
				benchmark: 'opc-single-slide-edit-v1',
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
					entrySha256: sha256(readFileSync(ENTRY)),
				},
				fixture: { path: DECK, bytes: fixture.byteLength, sha256: DECK_SHA256 },
				...result,
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
