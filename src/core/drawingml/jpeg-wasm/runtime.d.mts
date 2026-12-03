export interface JpegWasmRuntime {
	HEAPU8: Uint8Array;
	HEAPU32: Uint32Array;
	_malloc(length: number): number;
	_free(address: number): void;
	_encode_jpeg(address: number, width: number, height: number, outputLength: number): number;
	_recompress_jpeg(
		address: number,
		length: number,
		width: number,
		height: number,
		outputLength: number,
	): number;
}

export default function initialize(): Promise<JpegWasmRuntime>;
