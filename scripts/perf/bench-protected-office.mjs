import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const ENTRY = new URL('src/core/dist/crypto/index.mjs', ROOT);
const FIXTURES = new Map([
	[
		'report',
		{
			path: 'samples/docx/technical-report.docx',
			sha256: '708268a3bd8dbf65580d904bdfaefb8adb938df15691c31a4df201c9ea0cc293',
		},
	],
	[
		'deck',
		{
			path: 'src/core/pptx/__tests__/fixtures/e2e/36_Slides_Extra_Large_22_5_MB_578ce6bbf3.pptx',
			sha256: 'ddda91cd9fe88c5e34e0dbd154b088f4c0b6903300ca56eff0aa96979c0b564e',
		},
	],
]);
const PASSWORD = 'Public performance fixture only';
const EXPECTED_PROFILE = { scheme: 'agile', bits: 256, hash: 'SHA-512', spins: 100_000 };
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

export function verifyRoundTrip(engine, original, encrypted, recovered) {
	const streams = engine.openEncryptedPackage(encrypted);
	assert.ok(streams, 'Expected a password-protected Office package');
	const info = engine.parseEncryptionInfo(streams.encryptionInfo);
	assert.ok(info.isAgile && info.dataIntegrity, 'Expected integrity-protected Agile encryption');
	const profile = {
		scheme: 'agile',
		bits: info.keyData.keyBits,
		hash: info.keyData.hashAlgorithm,
		spins: info.passwordKeyEncryptor.spinCount,
	};
	assert.deepEqual(profile, EXPECTED_PROFILE, 'The protected-package workload changed');
	assert.equal(recovered.byteLength, original.byteLength, 'Recovered Office ZIP size changed');
	assert.equal(Buffer.compare(recovered, original), 0, 'Recovered Office ZIP bytes changed');
	return {
		profile,
		encryptedBytes: encrypted.byteLength,
		recoveredBytes: recovered.byteLength,
		recoveredSha256: sha256(recovered),
	};
}

export async function benchmarkProtectedOffice(engine, bytes, runs) {
	const first = { protect: [], authenticateAndUnlock: [] };
	const warm = { protect: [], authenticateAndUnlock: [] };
	const ciphertextHashes = new Set();
	let output;
	for (let run = 0; run <= runs; run++) {
		const samples = run === 0 ? first : warm;
		const encrypted = await time(
			() => engine.encryptOoxmlPackage(bytes, PASSWORD),
			samples.protect,
		);
		const recovered = await time(
			() => engine.decryptOoxmlPackage(encrypted, PASSWORD),
			samples.authenticateAndUnlock,
		);
		const verified = verifyRoundTrip(engine, bytes, encrypted, recovered);
		if (output) assert.deepEqual(verified, output, 'Verified output changed across samples');
		output = verified;
		const digest = sha256(encrypted);
		assert.ok(!ciphertextHashes.has(digest), 'Encryption reused previous ciphertext');
		ciphertextHashes.add(digest);
	}
	return {
		firstPasses: 1,
		warmRuns: runs,
		output: { ...output, verifiedRoundTrips: ciphertextHashes.size },
		timing: { firstPass: summarizeTimings(first), warm: summarizeTimings(warm) },
	};
}

async function main() {
	const { values } = parseArgs({
		options: {
			fixture: { type: 'string', default: 'report' },
			runs: { type: 'string', default: '5' },
		},
	});
	const fixture = FIXTURES.get(values.fixture);
	if (!fixture) throw new RangeError('--fixture must be report or deck');
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 30)
		throw new RangeError('--runs must be an integer between 1 and 30');
	const bytes = readFileSync(new URL(fixture.path, ROOT));
	assert.equal(sha256(bytes), fixture.sha256, 'The Office fixture changed');
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	console.log(
		JSON.stringify(
			{
				benchmark: 'office-password-round-trip-v1',
				revision,
				metadata: {
					node: process.version,
					openssl: process.versions.openssl,
					platform: process.platform,
					osRelease: release(),
					arch: process.arch,
					cpu: cpus()[0]?.model.trim(),
					logicalCpus: availableParallelism(),
					lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
					entrySha256: sha256(readFileSync(ENTRY)),
				},
				fixture: { ...fixture, bytes: bytes.byteLength },
				...(await benchmarkProtectedOffice(await import(ENTRY.href), bytes, runs)),
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
