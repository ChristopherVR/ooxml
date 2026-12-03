import type { JpegWasmRuntime } from './runtime.mjs';

let runtime: Promise<JpegWasmRuntime> | undefined;

/** Encode an already validated RGB raster as a standard quality-75, 4:2:0 JPEG. */
export async function encodePrintJpeg(
	width: number,
	height: number,
	rgb: Uint8Array,
): Promise<Uint8Array | undefined> {
	if (rgb.length !== width * height * 3 || !rgb.length || !globalThis.WebAssembly) return undefined;
	try {
		runtime ??= import('./runtime.mjs').then(({ default: initialize }) => initialize());
		const wasm = await runtime;
		const input = wasm._malloc(rgb.length);
		const length = wasm._malloc(4);
		let output = 0;
		try {
			if (!input || !length) return undefined;
			wasm.HEAPU8.set(rgb, input);
			output = wasm._encode_jpeg(input, width, height, length);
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
