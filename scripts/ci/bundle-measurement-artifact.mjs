import { execFileSync } from 'node:child_process';
import { unlinkSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const ENTRY = 'bundle-size.json';

// Normal bundle measurement archives are a few KiB. Bound the download and the decoded JSON
// separately so the comment workflow never interprets an unbounded report.
export const MAX_ARCHIVE_BYTES = 128 * 1024;
const MAX_MEASUREMENT_BYTES = 256 * 1024;
const EXTRACT_TIMEOUT_MS = 5_000;

export function checkBundleArchiveSize(size, limit = MAX_ARCHIVE_BYTES) {
	if (!Number.isSafeInteger(size) || size <= 0 || size > limit) {
		throw new Error('Bundle measurement archive is empty or outside the size limit.');
	}
}

/** Read only the expected report, never allowing the archive to create files itself. */
export function stageBundleMeasurement(
	archive,
	directory,
	{ archiveLimit = MAX_ARCHIVE_BYTES, measurementLimit = MAX_MEASUREMENT_BYTES } = {},
) {
	checkBundleArchiveSize(archive.byteLength, archiveLimit);
	const zipPath = join(directory, 'measurement.zip');
	writeFileSync(zipPath, archive, { flag: 'wx' });
	try {
		const list = readZip(['-Z', '-1', zipPath], 1024).toString('utf8');
		if (list !== ENTRY + '\n' && list !== ENTRY + '\r\n') {
			throw new Error('Bundle measurement archive must contain only bundle-size.json.');
		}
		const bytes = readZip(['-p', zipPath, ENTRY], measurementLimit);
		if (bytes.length > measurementLimit) {
			throw new Error('Bundle measurement exceeds the decoded size limit.');
		}
		let measurement;
		try {
			measurement = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes));
		} catch {
			throw new Error('Bundle measurement is not valid UTF-8 JSON.');
		}
		if (measurement === null || typeof measurement !== 'object' || Array.isArray(measurement)) {
			throw new Error('Bundle measurement must be a JSON object.');
		}
		const path = join(directory, ENTRY);
		writeFileSync(path, bytes, { flag: 'wx' });
		return path;
	} finally {
		unlinkSync(zipPath);
	}
}

function readZip(args, maxBuffer) {
	try {
		return execFileSync('unzip', args, {
			maxBuffer,
			timeout: EXTRACT_TIMEOUT_MS,
			// Both limits send one signal and then wait for the exit. SIGTERM once left an unzip running
			// that never exited, and the CI job with it.
			killSignal: 'SIGKILL',
			stdio: ['ignore', 'pipe', 'ignore'],
		});
	} catch {
		throw new Error('Bundle measurement archive cannot be read within the decode limits.');
	}
}
