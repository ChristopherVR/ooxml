import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

const PNG = 'data:image/png;base64,AA==';
const converter = vi.hoisted(() => ({
	loaded: false,
	convert: vi.fn<(input: ArrayBuffer) => Promise<string | null>>(),
}));

vi.mock('emf-converter', () => {
	converter.loaded = true;
	return { convertMetafileToDataUrl: converter.convert };
});

beforeEach(() => {
	vi.resetModules();
	converter.loaded = false;
	converter.convert.mockReset().mockResolvedValue(PNG);
});
afterEach(() => vi.unstubAllGlobals());

function buffer(...bytes: number[]): ArrayBuffer {
	return Uint8Array.from(bytes).buffer;
}

describe('convertMetafileToDataUrl', () => {
	it('loads emf-converter only on the first call and forwards every argument', async () => {
		const { convertMetafileToDataUrl } = await import('./metafile-convert');
		expect(converter.loaded).toBe(false);

		const buffer = new ArrayBuffer(4);
		await expect(
			Reflect.apply(convertMetafileToDataUrl, undefined, [buffer, undefined, 1]),
		).resolves.toBe(PNG);
		expect(converter.loaded).toBe(true);
		expect(converter.convert).toHaveBeenCalledWith(buffer, undefined, 1);
	});
});

describe('convertMetafilePreview', () => {
	it('coalesces pending work and reuses the result for equal bytes in distinct buffers', async () => {
		const { convertMetafilePreview } = await import('./metafile-convert');
		const input = buffer(1, 2, 3);
		const first = convertMetafilePreview(input);
		const next = convertMetafilePreview(buffer(1, 2, 3));
		new Uint8Array(input)[0] = 42;
		await expect(Promise.all([first, next])).resolves.toEqual([PNG, PNG]);
		await expect(convertMetafilePreview(buffer(1, 2, 3))).resolves.toBe(PNG);
		expect(converter.convert).toHaveBeenCalledTimes(1);
		expect(converter.convert).toHaveBeenCalledWith(buffer(1, 2, 3));
	});

	it('converts different bytes even if their length and CRC32 are equal', async () => {
		const { convertMetafilePreview } = await import('./metafile-convert');
		const otherPng = 'data:image/png;base64,AQ==';
		converter.convert.mockResolvedValueOnce(PNG).mockResolvedValueOnce(otherPng);
		const first = buffer(153, 195, 20, 113, 27, 44, 27, 5);
		const collision = buffer(154, 216, 48, 218, 162, 84, 49, 183);
		await expect(convertMetafilePreview(first)).resolves.toBe(PNG);
		await expect(convertMetafilePreview(collision)).resolves.toBe(otherPng);
		await expect(convertMetafilePreview(first)).resolves.toBe(PNG);
		expect(converter.convert).toHaveBeenCalledTimes(2);
	});

	it('retries failed conversions', async () => {
		const { convertMetafilePreview } = await import('./metafile-convert');
		converter.convert.mockResolvedValueOnce(null).mockRejectedValueOnce(new Error('timeout'));
		await expect(convertMetafilePreview(buffer(1))).resolves.toBeNull();
		await expect(convertMetafilePreview(buffer(1))).rejects.toThrow('timeout');
		await expect(convertMetafilePreview(buffer(1))).resolves.toBe(PNG);
		expect(converter.convert).toHaveBeenCalledTimes(3);
	});

	it('reconverts a preview when a browser font is added or removed', async () => {
		const { convertMetafilePreview } = await import('./metafile-convert');
		const faces = new Set<{ status: string }>();
		const fonts = { status: 'loaded', [Symbol.iterator]: () => faces.values() };
		vi.stubGlobal('document', { fonts });
		const newFont = { status: 'loaded' };
		const otherPng = 'data:image/png;base64,AQ==';
		await expect(convertMetafilePreview(buffer(1))).resolves.toBe(PNG);
		faces.add(newFont);
		converter.convert.mockResolvedValueOnce(otherPng);
		await expect(convertMetafilePreview(buffer(1))).resolves.toBe(otherPng);
		await expect(convertMetafilePreview(buffer(1))).resolves.toBe(otherPng);
		faces.delete(newFont);
		await expect(convertMetafilePreview(buffer(1))).resolves.toBe(PNG);
		expect(converter.convert).toHaveBeenCalledTimes(3);
	});

	it('evicts the least recently used preview when the count limit is reached', async () => {
		const { convertMetafilePreview } = await import('./metafile-convert');
		for (let i = 0; i < 64; i++) await convertMetafilePreview(buffer(i));
		await convertMetafilePreview(buffer(0));
		await convertMetafilePreview(buffer(64));
		await convertMetafilePreview(buffer(0));
		expect(converter.convert).toHaveBeenCalledTimes(65);
		await convertMetafilePreview(buffer(1));
		expect(converter.convert).toHaveBeenCalledTimes(66);
	});

	it('enforces a total byte limit and leaves oversized outputs uncached', async () => {
		const { convertMetafilePreview } = await import('./metafile-convert');
		const large = PNG + 'A'.repeat(5 * 1024 * 1024);
		const oversized = PNG + 'A'.repeat(9 * 1024 * 1024);
		converter.convert.mockResolvedValueOnce(large).mockResolvedValueOnce(large);
		await convertMetafilePreview(buffer(1));
		await convertMetafilePreview(buffer(2));
		await convertMetafilePreview(buffer(2));
		expect(converter.convert).toHaveBeenCalledTimes(2);
		await convertMetafilePreview(buffer(1));
		expect(converter.convert).toHaveBeenCalledTimes(3);
		converter.convert.mockResolvedValueOnce(oversized);
		await convertMetafilePreview(buffer(3));
		await convertMetafilePreview(buffer(2));
		expect(converter.convert).toHaveBeenCalledTimes(4);
		await expect(convertMetafilePreview(buffer(3))).resolves.toBe(PNG);
		expect(converter.convert).toHaveBeenCalledTimes(5);
	});
});
