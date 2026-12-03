import type { JpegWasmRuntime } from './runtime.mjs';

let runtime: Promise<JpegWasmRuntime> | undefined;

async function runEncoder(
	bytes: Uint8Array,
	encode: (wasm: JpegWasmRuntime, input: number, length: number) => number,
): Promise<Uint8Array | undefined> {
	if (!bytes.length || !globalThis.WebAssembly) return undefined;
	try {
		runtime ??= import('./runtime.mjs').then(({ default: initialize }) => initialize());
		const wasm = await runtime;
		let input = 0;
		let length = 0;
		let output = 0;
		try {
			input = wasm._malloc(bytes.length);
			length = wasm._malloc(4);
			if (!input || !length) return undefined;
			wasm.HEAPU8.set(bytes, input);
			output = encode(wasm, input, length);
			if (!output) return undefined;
			return wasm.HEAPU8.slice(output, output + wasm.HEAPU32[length / 4]!);
		} finally {
			wasm._free(output);
			wasm._free(length);
			wasm._free(input);
		}
	} catch {
		return undefined;
	}
}

/** Encode an already validated RGB raster as a standard quality-75, 4:2:0 JPEG. */
export async function encodePrintJpeg(
	width: number,
	height: number,
	rgb: Uint8Array,
): Promise<Uint8Array | undefined> {
	if (rgb.length !== width * height * 3) return undefined;
	return runEncoder(rgb, (wasm, input, length) => wasm._encode_jpeg(input, width, height, length));
}

/** Re-encode an inspected JPEG at its original dimensions for standard PDF export. */
export function recompressPrintJpeg(
	bytes: Uint8Array,
	width: number,
	height: number,
): Promise<Uint8Array | undefined> {
	return runEncoder(bytes, (wasm, input, length) =>
		wasm._recompress_jpeg(input, bytes.length, width, height, length),
	);
}
