import { describe, it, expect, vi, afterEach } from 'vitest';
import { readLimits } from './parse-worker';
import { createWorkerParser, workerHeapLimit, type WorkerLike } from './worker-parser';
import { demoDocument } from 'ooxml-core/visio/ui';
function fake(): WorkerLike {
	return { onmessage: null, onerror: null, postMessage: vi.fn(), terminate: vi.fn() };
}
afterEach(() => vi.useRealTimers());
const MiB = 1024 * 1024;
describe('memory of the parsing worker', () => {
	it('is what the page is told, less what the page took of the space both share', () => {
		const told = (jsHeapSizeLimit: number, usedJSHeapSize: number) =>
			workerHeapLimit({
				jsHeapSizeLimit: jsHeapSizeLimit * MiB,
				usedJSHeapSize: usedJSHeapSize * MiB,
			})! / MiB;
		expect(told(4192, 96)).toBe(4000);
		expect(told(2144, 600)).toBe(2144);
		expect(told(512, 100)).toBe(512);
		// Firefox and Safari tell nothing, and neither do a worker or Node.
		expect(workerHeapLimit(undefined)).toBeUndefined();
		expect(workerHeapLimit({})).toBeUndefined();
	});

	it('goes to the worker with every read', () => {
		vi.stubGlobal('performance', { memory: { jsHeapSizeLimit: 2144 * MiB, usedJSHeapSize: 0 } });
		try {
			const worker = fake();
			const parser = createWorkerParser(() => worker);
			void parser(new Uint8Array([1])).catch(() => {});
			const pages = parser.pages!(new Uint8Array([1]), ['1']).catch(() => {});
			const sent = vi.mocked(worker.postMessage).mock.calls.map(([request]) => request);
			expect(sent).toEqual([
				expect.objectContaining({ heapLimit: 2144 * MiB }),
				expect.objectContaining({ heapLimit: 2144 * MiB, pages: ['1'] }),
			]);
			parser.cancel?.();
			return pages;
		} finally {
			vi.unstubAllGlobals();
		}
	});

	it('keeps to the budget of the host when pages are read again', () => {
		const worker = fake();
		const parser = createWorkerParser(() => worker);
		const read = [
			parser(new Uint8Array([1]), { limits: { maxXmlHeapBytes: 64 * MiB, maxEntries: 10 } }),
			parser.pages!(new Uint8Array([1]), ['1']),
		];
		expect(vi.mocked(worker.postMessage).mock.calls[1]![0]).toMatchObject({
			pages: ['1'],
			limits: { maxXmlHeapBytes: 64 * MiB },
		});
		parser.cancel?.();
		return Promise.allSettled(read);
	});

	it('sets the budget of a read as on a host, and leaves edits their own', () => {
		const { limits, editXmlHeapBytes } = readLimits({
			heapLimit: 4000 * MiB,
			limits: { maxEntries: 10 },
		});
		expect(limits).toEqual({ maxEntries: 10, maxXmlHeapBytes: 2340 * MiB });
		expect(editXmlHeapBytes).toBeGreaterThan(0);
		// A phone that tells less than a worker is taken to have gets less.
		expect(readLimits({ heapLimit: 512 * MiB }).limits).toEqual({ maxXmlHeapBytes: 160 * MiB });
		const host = { maxXmlHeapBytes: 64 * MiB };
		// The host's own budget is for reads: an edit past the worker's would fail after it was offered.
		for (const heapLimit of [4000 * MiB, undefined])
			expect(readLimits({ ...(heapLimit && { heapLimit }), limits: host })).toEqual({
				limits: host,
				editXmlHeapBytes,
			});
		expect(readLimits({})).toEqual({});
	});
});
describe('isolated parser lifecycle', () => {
	it('checks the configured input size before posting package limits to the worker', async () => {
		const worker = fake();
		const factory = vi.fn(() => worker);
		const parser = createWorkerParser(factory);
		const bytes = new Uint8Array([1, 2]);
		await expect(parser(bytes, { limits: { maxInputBytes: 1 } })).rejects.toMatchObject({
			code: 'LIMIT_INPUT',
		});
		await expect(parser(bytes, { limits: { maxInputBytes: Infinity } })).rejects.toMatchObject({
			code: 'INVALID_LIMITS',
		});
		expect(factory).not.toHaveBeenCalled();
		const limits = { maxInputBytes: bytes.byteLength, maxEntries: 10 };
		const load = parser(bytes, { limits });
		expect(worker.postMessage).toHaveBeenCalledWith({ bytes: bytes.buffer, limits }, [
			bytes.buffer,
		]);
		worker.onmessage?.({ data: { ok: true, document: demoDocument } } as MessageEvent);
		await expect(load).resolves.toBe(demoDocument);
	});

	it('transfers a copy and releases the worker on success', async () => {
		const worker = fake(),
			parser = createWorkerParser(() => worker);
		const bytes = new Uint8Array([1, 2]);
		const load = parser(bytes);
		expect(worker.postMessage).toHaveBeenCalled();
		const sent = vi.mocked(worker.postMessage).mock.calls[0]![0];
		expect(sent).not.toBe(bytes.buffer);
		worker.onmessage?.({ data: { ok: true, document: demoDocument } } as MessageEvent);
		await expect(load).resolves.toBe(demoDocument);
		expect(worker.terminate).toHaveBeenCalledTimes(1);
		expect(worker.onmessage).toBeNull();
	});
	it('rejects and terminates a superseded parse', async () => {
		const worker = fake(),
			parser = createWorkerParser(() => worker);
		const load = parser(new ArrayBuffer(0));
		parser.cancel?.();
		await expect(load).rejects.toMatchObject({ name: 'AbortError' });
		expect(worker.terminate).toHaveBeenCalledTimes(1);
	});
	it('enforces a parent-side hard timeout', async () => {
		vi.useFakeTimers();
		const worker = fake(),
			parser = createWorkerParser(() => worker, 20);
		const load = parser(new ArrayBuffer(0));
		const rejection = expect(load).rejects.toThrow('isolated parsing limit');
		await vi.advanceTimersByTimeAsync(20);
		await rejection;
		expect(worker.terminate).toHaveBeenCalledOnce();
	});
	it('reports worker errors without unsafe fallback parsing', async () => {
		const worker = fake(),
			parser = createWorkerParser(() => worker);
		const load = parser(new ArrayBuffer(0));
		worker.onerror?.({ message: 'Worker blocked' } as ErrorEvent);
		await expect(load).rejects.toThrow('Worker blocked');
		expect(worker.terminate).toHaveBeenCalledOnce();
	});
});

it('times out a stalled converter worker and ignores late completion before a fresh import', async () => {
	vi.useFakeTimers();
	const first = fake(),
		second = fake();
	const factory = vi.fn().mockReturnValueOnce(first).mockReturnValueOnce(second);
	const parser = createWorkerParser(factory, 20);
	const stalled = parser(new ArrayBuffer(1));
	const late = first.onmessage;
	const rejected = expect(stalled).rejects.toThrow('isolated parsing limit');
	await vi.advanceTimersByTimeAsync(20);
	await rejected;
	const next = parser(new ArrayBuffer(1));
	late?.({ data: { ok: true, document: demoDocument } } as MessageEvent);
	expect(second.terminate).not.toHaveBeenCalled();
	second.onmessage?.({ data: { ok: true, document: demoDocument } } as MessageEvent);
	await expect(next).resolves.toBe(demoDocument);
	expect(first.terminate).toHaveBeenCalledOnce();
	expect(second.terminate).toHaveBeenCalledOnce();
});

describe('the worker kept between page reads', () => {
	const ok = (worker: WorkerLike) =>
		worker.onmessage?.({ data: { ok: true, document: demoDocument } } as MessageEvent);

	it('serves the next page read and is released by a whole read', async () => {
		const first = fake(),
			second = fake();
		const factory = vi.fn().mockReturnValueOnce(first).mockReturnValueOnce(second);
		const parser = createWorkerParser(factory);
		const one = parser.pages!(new Uint8Array([1]), ['5']);
		ok(first);
		await one;
		expect(first.terminate).not.toHaveBeenCalled();
		const two = parser.pages!(new Uint8Array([2]), ['5']);
		expect(factory).toHaveBeenCalledTimes(1);
		expect(first.postMessage).toHaveBeenCalledTimes(2);
		ok(first);
		await two;
		const whole = parser(new Uint8Array([3]));
		expect(first.terminate).toHaveBeenCalledOnce();
		expect(factory).toHaveBeenCalledTimes(2);
		ok(second);
		await whole;
		expect(second.terminate).toHaveBeenCalledOnce();
	});

	it('is ended by a failure and by dispose', async () => {
		const first = fake(),
			second = fake();
		const factory = vi.fn().mockReturnValueOnce(first).mockReturnValueOnce(second);
		const parser = createWorkerParser(factory);
		const failed = parser.pages!(new Uint8Array([1]), ['5']);
		first.onerror?.({ message: 'bad' } as ErrorEvent);
		await expect(failed).rejects.toThrow('bad');
		expect(first.terminate).toHaveBeenCalledOnce();
		const next = parser.pages!(new Uint8Array([1]), ['5']);
		expect(factory).toHaveBeenCalledTimes(2);
		ok(second);
		await next;
		parser.dispose?.();
		expect(second.terminate).toHaveBeenCalledOnce();
	});
});
