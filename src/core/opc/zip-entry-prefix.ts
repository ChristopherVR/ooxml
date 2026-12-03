import type JSZip from 'jszip';

/** The part of JSZip's stream helper this module uses (its typings omit `internalStream`). */
interface PrefixStream {
	on(event: 'data', listener: (chunk: Uint8Array) => void): PrefixStream;
	on(event: 'error', listener: (error: unknown) => void): PrefixStream;
	on(event: 'end', listener: () => void): PrefixStream;
	pause(): PrefixStream;
	resume(): PrefixStream;
}

interface StreamingEntry {
	internalStream?: (type: 'uint8array') => PrefixStream;
}

/**
 * The first `min(count, size)` bytes of a package entry, inflating no more than the chunks that
 * hold them. JSZip's stream is paused as soon as enough bytes arrived; the rest is never inflated.
 * Unlike a whole-entry read this does not verify the entry's CRC-32, which the callers do not
 * need: they only read headers to measure a media part. A JSZip without streams reads the entry.
 */
export function readZipEntryPrefix(file: JSZip.JSZipObject, count: number): Promise<Uint8Array> {
	const entry = file as unknown as StreamingEntry;
	if (typeof entry.internalStream !== 'function') {
		return file.async('uint8array').then((bytes) => bytes.subarray(0, count));
	}
	const open = entry.internalStream.bind(file);
	return new Promise((resolve, reject) => {
		const chunks: Uint8Array[] = [];
		let length = 0;
		let settled = false;
		const finish = (): void => {
			if (settled) {
				return;
			}
			settled = true;
			const prefix = new Uint8Array(Math.min(length, count));
			let offset = 0;
			for (const chunk of chunks) {
				const part = chunk.subarray(0, prefix.length - offset);
				prefix.set(part, offset);
				offset += part.length;
				if (offset >= prefix.length) {
					break;
				}
			}
			resolve(prefix);
		};
		const stream = open('uint8array');
		stream
			.on('data', (chunk) => {
				chunks.push(chunk);
				length += chunk.length;
				if (length >= count) {
					stream.pause();
					finish();
				}
			})
			.on('error', (error) => {
				if (!settled) {
					settled = true;
					reject(error instanceof Error ? error : new Error(String(error)));
				}
			})
			.on('end', finish)
			.resume();
	});
}
