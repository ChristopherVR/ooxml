import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { replaceTitle, verifySavedPackage } from './bench-opc.mjs';

const original = '<a:t>ROAD TRIP</a:t>';
const edited = '<a:t>TRIP REVIEW &amp; NOTES</a:t>';

test('changes exactly one title and rejects a missing or ambiguous edit', () => {
	assert.equal(replaceTitle(`<p>${original}</p>`), `<p>${edited}</p>`);
	assert.throws(() => replaceTitle(edited), /exactly one/);
	assert.throws(() => replaceTitle(original.repeat(2)), /exactly one/);
});

test('refuses an unapplied edit or changed unchanged payload', () => {
	const slide = 'ppt/slides/slide1.xml';
	const media = 'ppt/media/image1.png';
	const entry = (text) => {
		const compressedData = new TextEncoder().encode(text);
		return {
			method: 0,
			crc: 1,
			uncompressedSize: compressedData.length,
			compressedSize: compressedData.length,
			compressedData,
		};
	};
	const order = [slide, media];
	const archive = (title, payload) => ({
		order,
		entries: new Map([
			[slide, entry(title)],
			[media, entry(payload)],
		]),
	});
	const before = archive(original, 'picture');
	const opc = {
		indexZipArchive: (saved) => saved,
		inflateZipEntry: ({ compressedData }, options) => {
			assert.equal(options.verifyCrc, true);
			return compressedData;
		},
	};
	assert.deepEqual(verifySavedPackage(opc, before, archive(edited, 'picture'), edited), {
		unchangedParts: 1,
		unchangedCompressedBytes: 7,
	});
	assert.throws(() => verifySavedPackage(opc, before, before, edited), /did not round-trip/);
	assert.throws(
		() => verifySavedPackage(opc, before, archive(edited, 'changed'), edited),
		/Payload changed/,
	);
});

test('invalid sample counts fail before loading the built engine', () => {
	const script = fileURLToPath(new URL('./bench-opc.mjs', import.meta.url));
	for (const value of ['0', '1.5', '51', '1e1']) {
		const result = spawnSync(process.execPath, [script, '--runs', value], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, /--runs must be an integer/);
	}
});
