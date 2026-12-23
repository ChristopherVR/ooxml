import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { delimiter, join } from 'node:path';
import { test } from 'node:test';
import { compare } from '../perf/bundle-size.mjs';
import { checkBundleArchiveSize, stageBundleMeasurement } from './bundle-measurement-artifact.mjs';

// Ordinary single-file ZIPs made with Python zipfile, containing a small JSON report, a
// different filename, and invalid JSON respectively. The limit tests reuse the normal samples.
const MEASUREMENT = Buffer.from(
	'UEsDBBQAAAAIAAAAIVzlC1LUMQAAADMAAAAQAAAAYnVuZGxlLXNpemUuanNvbqtWSs0rKcpMLVayqlbKz6/IzdFNzi9K1QcyQCJFieVKVkaGOkrpVZkFSlaGxrW1tQBQSwECFAAUAAAACAAAACFc5QtS1DEAAAAzAAAAEAAAAAAAAAAAAAAAgAEAAAAAYnVuZGxlLXNpemUuanNvblBLBQYAAAAAAQABAD4AAABfAAAAAAA=',
	'base64',
);
const OTHER_ENTRY = Buffer.from(
	'UEsDBBQAAAAIAAAAIVxDv6ajBAAAAAIAAAAKAAAAbm90ZXMuanNvbquuBQBQSwECFAAUAAAACAAAACFcQ7+mowQAAAACAAAACgAAAAAAAAAAAAAAgAEAAAAAbm90ZXMuanNvblBLBQYAAAAAAQABADgAAAAsAAAAAAA=',
	'base64',
);
const INVALID_JSON = Buffer.from(
	'UEsDBBQAAAAIAAAAIVzSJhnwCgAAAAgAAAAQAAAAYnVuZGxlLXNpemUuanNvbsvLL1HwCvb3AwBQSwECFAAUAAAACAAAACFc0iYZ8AoAAAAIAAAAEAAAAAAAAAAAAAAAgAEAAAAAYnVuZGxlLXNpemUuanNvblBLBQYAAAAAAQABAD4AAAA4AAAAAAA=',
	'base64',
);

// The hosted workflow already has Info-ZIP. Portable local verification on Windows need not
// install it; when Git for Windows' usr/bin is on PATH these tests run on Windows too.
const unzipMissingOnWindows =
	process.platform === 'win32' && spawnSync('unzip', ['-v'], { stdio: 'ignore' }).status !== 0;
const withUnzip = { skip: unzipMissingOnWindows ? 'Info-ZIP is not on PATH' : false };

function withDirectory(run) {
	const root = mkdtempSync(join(tmpdir(), 'bundle-measurement-'));
	const dir = join(root, 'report');
	mkdirSync(dir);
	try {
		run(dir);
	} finally {
		rmSync(root, { recursive: true, force: true });
	}
}

test('rejects invalid size metadata before downloading a measurement', () => {
	for (const size of [undefined, NaN, 0, -1, 1.5, 33]) {
		assert.throws(() => checkBundleArchiveSize(size, 32), /outside the size limit/u);
	}
	assert.doesNotThrow(() => checkBundleArchiveSize(32, 32));
});

test('stages the real report shape for the comment and leaves no ZIP', withUnzip, () => {
	withDirectory((dir) => {
		const staged = stageBundleMeasurement(MEASUREMENT, dir);
		assert.equal(staged, join(dir, 'bundle-size.json'));
		const report = JSON.parse(readFileSync(staged, 'utf8'));
		assert.deepEqual(report, { entries: { 'ooxml-core/xml': { raw: 21, gzip: 13 } } });
		assert.match(compare({}, report).body, /ooxml-core\/xml.*new/u);
		assert.deepEqual(readdirSync(dir), ['bundle-size.json']);
	});
});

test('rejects a received archive over the independent byte limit', () => {
	withDirectory((dir) => {
		assert.throws(
			() => stageBundleMeasurement(MEASUREMENT, dir, { archiveLimit: MEASUREMENT.length - 1 }),
			/outside the size limit/u,
		);
		assert.deepEqual(readdirSync(dir), []);
	});
});

test(
	'rejects an ordinary report over the decoded limit without leaving any file',
	withUnzip,
	() => {
		withDirectory((dir) => {
			assert.throws(
				() => stageBundleMeasurement(MEASUREMENT, dir, { measurementLimit: 32 }),
				/decode limits|decoded size limit/u,
			);
			assert.deepEqual(readdirSync(dir), []);
		});
	},
);

test(
	'stops an unzip that ignores SIGTERM once it passes the decoded limit',
	{ skip: process.platform === 'win32' ? 'needs a POSIX shell script on PATH' : false },
	() => {
		withDirectory((dir) => {
			const bin = join(dir, '..', 'bin');
			mkdirSync(bin);
			const script = [
				'#!/bin/sh',
				"trap '' TERM",
				'if [ "$1" = -Z ]; then echo bundle-size.json; exit; fi',
				"printf '%064d' 0",
				'exec sleep 20',
			];
			writeFileSync(join(bin, 'unzip'), `${script.join('\n')}\n`, { mode: 0o755 });
			const path = process.env.PATH;
			process.env.PATH = `${bin}${delimiter}${path}`;
			const started = performance.now();
			try {
				assert.throws(
					() => stageBundleMeasurement(MEASUREMENT, dir, { measurementLimit: 32 }),
					/decode limits/u,
				);
			} finally {
				process.env.PATH = path;
			}
			assert.ok(performance.now() - started < 15_000, 'the extraction was not stopped');
			assert.deepEqual(readdirSync(dir), []);
		});
	},
);

test('rejects an artifact missing the named measurement', withUnzip, () => {
	withDirectory((dir) => {
		assert.throws(() => stageBundleMeasurement(OTHER_ENTRY, dir), /must contain only bundle-size/u);
		assert.deepEqual(readdirSync(dir), []);
	});
});

test('rejects invalid JSON before recording a measurement', withUnzip, () => {
	withDirectory((dir) => {
		assert.throws(() => stageBundleMeasurement(INVALID_JSON, dir), /not valid UTF-8 JSON/u);
		assert.deepEqual(readdirSync(dir), []);
	});
});
