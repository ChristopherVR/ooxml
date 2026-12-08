import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { benchmarkProtectedOffice, verifyRoundTrip } from './bench-protected-office.mjs';

const script = fileURLToPath(new URL('./bench-protected-office.mjs', import.meta.url));
const bytes = Uint8Array.of(7, 8, 9);
const info = {
	isAgile: true,
	dataIntegrity: {},
	keyData: { keyBits: 256, hashAlgorithm: 'SHA-512' },
	passwordKeyEncryptor: { spinCount: 100_000 },
};
const stub = {
	openEncryptedPackage: () => ({ encryptionInfo: Uint8Array.of(0) }),
	parseEncryptionInfo: () => info,
};

test('verifies the Agile work profile and every recovered byte', () => {
	const result = verifyRoundTrip(stub, bytes, Uint8Array.of(0), bytes);
	assert.deepEqual(result.profile, { scheme: 'agile', bits: 256, hash: 'SHA-512', spins: 100_000 });
	assert.equal(result.recoveredBytes, 3);
	assert.throws(
		() => verifyRoundTrip(stub, bytes, Uint8Array.of(0), Uint8Array.of(7, 6, 9)),
		/ZIP bytes changed/,
	);
	assert.throws(
		() =>
			verifyRoundTrip(
				{ ...stub, parseEncryptionInfo: () => ({ ...info, dataIntegrity: undefined }) },
				bytes,
				Uint8Array.of(0),
				bytes,
			),
		/Expected integrity-protected Agile encryption/,
	);
	assert.throws(
		() =>
			verifyRoundTrip(
				{
					...stub,
					parseEncryptionInfo: () => ({ ...info, passwordKeyEncryptor: { spinCount: 1 } }),
				},
				bytes,
				Uint8Array.of(0),
				bytes,
			),
		/workload changed/,
	);
});

test('uses the shipped defaults and decrypts each fresh encryption, including the first', async () => {
	let protectedCount = 0;
	let unlockedCount = 0;
	const result = await benchmarkProtectedOffice(
		{
			...stub,
			async encryptOoxmlPackage(input, password, options) {
				assert.equal(input, bytes);
				assert.equal(options, undefined);
				assert.ok(password);
				return Uint8Array.of(++protectedCount);
			},
			async decryptOoxmlPackage(input, password, options) {
				assert.equal(input[0], ++unlockedCount);
				assert.equal(options, undefined);
				assert.ok(password);
				return bytes.slice();
			},
		},
		bytes,
		2,
	);
	assert.equal(protectedCount, 3);
	assert.equal(unlockedCount, 3);
	assert.equal(result.firstPasses, 1);
	assert.equal(result.warmRuns, 2);
	assert.equal(result.output.verifiedRoundTrips, 3);
	assert.ok(result.timing.firstPass.protect.wallMs.median >= 0);
	assert.ok(result.timing.warm.authenticateAndUnlock.wallMs.median >= 0);
});

test('rejects unsupported fixtures and unbounded run counts before a build is needed', () => {
	for (const { args, message } of [
		{ args: ['--fixture', 'unknown'], message: /--fixture must be report or deck/ },
		{ args: ['--runs', '31'], message: /--runs must be an integer between 1 and 30/ },
	]) {
		const result = spawnSync(process.execPath, [script, ...args], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, message);
	}
});

test('rejects a benchmark that reuses a previous protected package', async () => {
	await assert.rejects(
		benchmarkProtectedOffice(
			{
				...stub,
				encryptOoxmlPackage: async () => Uint8Array.of(0),
				decryptOoxmlPackage: async () => bytes.slice(),
			},
			bytes,
			1,
		),
		/Encryption reused previous ciphertext/,
	);
});
