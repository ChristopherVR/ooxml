import { zlibSync } from 'fflate';

type NodeZlib = { deflateSync?: (data: Uint8Array) => Uint8Array };
let nativeDeflate: ((data: Uint8Array) => Uint8Array) | undefined | null = null;

function getNativeDeflate(): ((data: Uint8Array) => Uint8Array) | undefined {
	if (nativeDeflate !== null) return nativeDeflate;
	try {
		const proc = (globalThis as { process?: { getBuiltinModule?: (id: string) => unknown } })
			.process;
		const mod = proc?.getBuiltinModule?.('node:zlib') as NodeZlib | undefined;
		nativeDeflate = typeof mod?.deflateSync === 'function' ? mod.deflateSync : undefined;
	} catch {
		nativeDeflate = undefined;
	}
	return nativeDeflate;
}

/**
 * The zlib (RFC 1950) stream of `data`, deflated synchronously. Uses Node's native `zlib` when
 * available (via `process.getBuiltinModule`, keeping browser bundles free of Node imports) and
 * falls back to `fflate` everywhere else.
 */
export function zlibCompress(data: Uint8Array): Uint8Array {
	const deflate = getNativeDeflate();
	if (deflate) {
		const out = deflate(data);
		return new Uint8Array(out.buffer, out.byteOffset, out.byteLength);
	}
	return zlibSync(data);
}
