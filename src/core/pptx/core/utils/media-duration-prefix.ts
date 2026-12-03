/**
 * Media duration from the start of a part, for packages that deflate their media.
 *
 * `estimateMediaDurationMs` needs bytes, and inflating a multi-megabyte audio or video part to
 * read a few kilobytes of header dominated the load of decks with narration. When the archive
 * tells us the part's total size, the formats whose duration lives at the start of the file can
 * be read from a prefix: an MP3 (first frame, optional VBR header, and the total length) and an
 * ISO-BMFF file whose `moov` box sits within the first couple of megabytes, before the media data. Every other case answers `null`, and the
 * caller reads the whole part exactly as before, so a duration never changes, only how much is
 * inflated to get it.
 *
 * @module media-duration-prefix
 */
import {
	estimateIsoBmffDurationMs,
	looksLikeIsoBmff,
	planIsoBmffMoov,
} from './media-duration-isobmff';
import { analyzeMp3, skipId3v2 } from './media-duration-mp3';

/** Parts at or below this size are read whole: the saving would be noise. */
const MIN_PREFIX_BYTES = 512 * 1024;
/** The first read; enough for a file type check, ID3 tags and most `moov` boxes. */
const FIRST_READ_BYTES = 64 * 1024;
/** The most this module inflates before it gives up and lets the caller read everything. */
const MAX_PREFIX_BYTES = 8 * 1024 * 1024;
/**
 * The most an ISO-BMFF probe requests across all its reads. A `moov` box that has not shown up
 * within this much of the start means the media data comes first, and every read restarts the
 * inflation at byte 0, so the whole-part read is cheaper.
 */
const MAX_MOOV_PROBE_BYTES = 2 * 1024 * 1024;
/** Bytes after an MP3's first frame that must be present for its header checks to match. */
const MP3_FRAME_SLACK = 4096;

/** Returns the first `min(count, total)` bytes of a part. */
export type PrefixReader = (count: number) => Promise<Uint8Array>;

function startsWith(bytes: Uint8Array, ...codes: number[]): boolean {
	return codes.every((code, index) => bytes[index] === code);
}

async function isoBmffDuration(
	head: Uint8Array,
	totalBytes: number,
	read: PrefixReader,
): Promise<number | undefined | null> {
	let prefix = head;
	for (let round = 0; round < 8; round++) {
		const plan = planIsoBmffMoov(prefix, totalBytes);
		if (plan.status === 'found') {
			return estimateIsoBmffDurationMs(prefix.subarray(0, plan.end));
		}
		if (
			plan.status === 'unknown' ||
			plan.bytes > MAX_PREFIX_BYTES ||
			plan.bytes > MAX_MOOV_PROBE_BYTES ||
			plan.bytes > totalBytes
		) {
			return null;
		}
		prefix = await read(plan.bytes);
		if (prefix.length < plan.bytes) {
			return null;
		}
	}
	return null;
}

async function mp3Duration(
	head: Uint8Array,
	totalBytes: number,
	read: PrefixReader,
): Promise<number | undefined | null> {
	const needed = skipId3v2(head) + MP3_FRAME_SLACK;
	if (needed > MAX_PREFIX_BYTES) {
		return null;
	}
	let prefix = head;
	if (prefix.length < needed) {
		prefix = await read(needed);
		// An entry that is shorter than its header claims has to be read whole.
		if (prefix.length < Math.min(needed, totalBytes)) {
			return null;
		}
	}
	const { durationMs, frameOffset } = analyzeMp3(prefix, totalBytes);
	// A frame found too close to the end of the prefix could have header fields cut short.
	if (durationMs === undefined || frameOffset === undefined || frameOffset + 256 > prefix.length) {
		return null;
	}
	return durationMs;
}

/**
 * The duration `estimateMediaDurationMs` would give for the whole part, read from a prefix of it,
 * or `null` when the whole part has to be read to be sure.
 */
export async function estimateMediaDurationFromPrefix(
	totalBytes: number,
	read: PrefixReader,
): Promise<number | undefined | null> {
	if (!Number.isSafeInteger(totalBytes) || totalBytes <= MIN_PREFIX_BYTES) {
		return null;
	}
	try {
		const head = await read(FIRST_READ_BYTES);
		if (head.length < 16) {
			return null;
		}
		// The same order as `estimateMediaDurationMs`.
		if (
			startsWith(head, 0x52, 0x49, 0x46, 0x46) || // RIFF
			startsWith(head, 0x4f, 0x67, 0x67, 0x53) || // OggS
			startsWith(head, 0x1a, 0x45, 0xdf, 0xa3) // EBML
		) {
			return null;
		}
		if (looksLikeIsoBmff(head)) {
			return await isoBmffDuration(head, totalBytes, read);
		}
		if (startsWith(head, 0x49, 0x44, 0x33) || (head[0] === 0xff && (head[1]! & 0xe0) === 0xe0)) {
			return await mp3Duration(head, totalBytes, read);
		}
		return null;
	} catch {
		return null;
	}
}
