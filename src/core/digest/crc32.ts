// IEEE 802.3 CRC-32 (the zip, PNG and gzip checksum), slice-by-4 in script and Node's native
// `zlib.crc32` for longer inputs where the runtime has it.

// Slice-by-4 tables (4 KiB): T0 is the classic byte table, Tk advances a byte k more positions.
const T0 = new Uint32Array(256);
const T1 = new Uint32Array(256);
const T2 = new Uint32Array(256);
const T3 = new Uint32Array(256);
for (let i = 0; i < 256; i++) {
	let c = i;
	for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
	T0[i] = c >>> 0;
}
for (let i = 0; i < 256; i++) {
	const c1 = T0[T0[i]! & 0xff]! ^ (T0[i]! >>> 8);
	const c2 = T0[c1 & 0xff]! ^ (c1 >>> 8);
	T1[i] = c1 >>> 0;
	T2[i] = c2 >>> 0;
	T3[i] = (T0[c2 & 0xff]! ^ (c2 >>> 8)) >>> 0;
}

/** Below this many bytes the call into native code costs more than the script loop. */
const NATIVE_MIN_BYTES = 512;

type NativeCrc32 = (data: Uint8Array, value?: number) => number;
let native: NativeCrc32 | undefined | null = null;

function nativeCrc32(): NativeCrc32 | undefined {
	if (native !== null) return native;
	try {
		const proc = (globalThis as { process?: { getBuiltinModule?: (id: string) => unknown } })
			.process;
		const mod = proc?.getBuiltinModule?.('node:zlib') as { crc32?: unknown } | undefined;
		native = typeof mod?.crc32 === 'function' ? (mod.crc32 as NativeCrc32) : undefined;
	} catch {
		native = undefined;
	}
	return native;
}

function scriptCrc32(bytes: Uint8Array, crc: number): number {
	let c = crc;
	let i = 0;
	const end4 = bytes.length - 3;
	while (i < end4) {
		c ^= bytes[i]! | (bytes[i + 1]! << 8) | (bytes[i + 2]! << 16) | (bytes[i + 3]! << 24);
		c = T3[c & 0xff]! ^ T2[(c >>> 8) & 0xff]! ^ T1[(c >>> 16) & 0xff]! ^ T0[c >>> 24]!;
		i += 4;
	}
	while (i < bytes.length) c = T0[(c ^ bytes[i++]!) & 0xff]! ^ (c >>> 8);
	return c >>> 0;
}

/**
 * The raw CRC-32 register after feeding `bytes` to `crc` (start `0xffffffff`). The checksum is
 * `(crc32(bytes) ^ 0xffffffff) >>> 0`; pass a previous result as `crc` to continue a running one.
 * See {@link ieeeCrc32} for the finished checksum in one call.
 */
export function crc32(bytes: Uint8Array, crc = 0xffffffff): number {
	if (bytes.length >= NATIVE_MIN_BYTES) {
		const fast = nativeCrc32();
		if (fast) return (fast(bytes, (crc ^ 0xffffffff) >>> 0) ^ 0xffffffff) >>> 0;
	}
	return scriptCrc32(bytes, crc);
}

/** The finished IEEE 802.3 CRC-32 checksum of `bytes` (the value zip and PNG headers store). */
export function ieeeCrc32(bytes: Uint8Array): number {
	return (crc32(bytes) ^ 0xffffffff) >>> 0;
}
