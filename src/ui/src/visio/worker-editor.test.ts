import { afterEach, expect, it, vi } from 'vitest';
import {
	createWorkerEditor,
	type EditWorkerAdvances,
	type EditWorkerLike,
	type EditWorkerRequest,
} from './worker-editor';
import { demoDocument } from 'ooxml-core/visio/ui';
function fake(): EditWorkerLike {
	return { onmessage: null, onerror: null, postMessage: vi.fn(), terminate: vi.fn() };
}
/** What the editor posted first: the edit request. */
const request = (worker: EditWorkerLike) =>
	vi.mocked(worker.postMessage).mock.calls[0]![0] as EditWorkerRequest;
const command = { type: 'replace-plain-text' as const, pageId: '0', shapeId: '1', text: 'text' };
const response = () => ({
	ok: true,
	bytes: new Uint8Array([2]),
	document: demoDocument,
	changedParts: ['page.xml'],
	diagnostics: [],
});
afterEach(() => vi.useRealTimers());
it('copies borrowed source/commands and cleans up success', async () => {
	const worker = fake(),
		edit = createWorkerEditor(() => worker),
		source = new Uint8Array([1]),
		commands = [{ ...command }];
	const pending = edit(source, commands);
	const sent = request(worker);
	source[0] = 8;
	commands[0]!.text = 'changed';
	expect(new Uint8Array(sent.bytes)[0]).toBe(1);
	expect(sent.edits[0]).toMatchObject({ text: 'text' });
	worker.onmessage?.({ data: response() } as MessageEvent);
	await expect(pending).resolves.toMatchObject({ bytes: new Uint8Array([2]) });
	expect(worker.terminate).toHaveBeenCalledOnce();
	expect(worker.onmessage).toBeNull();
});
it('cancels and ignores late responses from an obsolete worker', async () => {
	const first = fake(),
		second = fake(),
		edit = createWorkerEditor(vi.fn().mockReturnValueOnce(first).mockReturnValueOnce(second));
	const pending = edit(new Uint8Array([1]), [command]);
	const rejected = expect(pending).rejects.toMatchObject({ name: 'AbortError' });
	const late = first.onmessage;
	const next = edit(new Uint8Array([1]), [command]);
	await rejected;
	late?.({ data: response() } as MessageEvent);
	expect(second.terminate).not.toHaveBeenCalled();
	second.onmessage?.({ data: response() } as MessageEvent);
	await next;
	expect(first.terminate).toHaveBeenCalledOnce();
});

it('reuses a successful worker and stops it after 15 seconds idle', async () => {
	vi.useFakeTimers();
	const worker = fake();
	const factory = vi.fn(() => worker);
	const edit = createWorkerEditor(factory);
	const first = edit(new Uint8Array([1]), [command]);
	worker.onmessage?.({ data: { ...response(), keepAlive: true } } as MessageEvent);
	await first;
	expect(worker.terminate).not.toHaveBeenCalled();
	await vi.advanceTimersByTimeAsync(14_000);
	const second = edit(new Uint8Array([2]), [command]);
	await vi.advanceTimersByTimeAsync(2_000);
	expect(worker.terminate).not.toHaveBeenCalled();
	worker.onmessage?.({ data: { ...response(), keepAlive: true } } as MessageEvent);
	await second;
	expect(factory).toHaveBeenCalledOnce();
	await vi.advanceTimersByTimeAsync(15_000);
	expect(worker.terminate).toHaveBeenCalledOnce();
});
it('terminates workers at the hard timeout', async () => {
	vi.useFakeTimers();
	const worker = fake(),
		edit = createWorkerEditor(() => worker, 20);
	const pending = edit(new Uint8Array([1]), [command]);
	const rejected = expect(pending).rejects.toMatchObject({
		code: 'LIMIT_RUNTIME',
		message: 'This change took too long and was stopped. The drawing is unchanged.',
	});
	await vi.advanceTimersByTimeAsync(20);
	await rejected;
	expect(worker.terminate).toHaveBeenCalledOnce();
});
it('preserves core error code and rejects malformed result without fallback', async () => {
	for (const data of [
		{ ok: false, code: 'UNSUPPORTED_TEXT_EDIT', message: 'Fields unsupported' },
		{ ok: true, bytes: 'bad' },
		{ ...response(), diagnostics: [{}] },
		{ ...response(), changedParts: [1] },
	]) {
		const worker = fake(),
			edit = createWorkerEditor(() => worker);
		const pending = edit(new Uint8Array([1]), [command]);
		worker.onmessage?.({ data } as MessageEvent);
		if ('code' in data)
			await expect(pending).rejects.toMatchObject({ code: 'UNSUPPORTED_TEXT_EDIT' });
		else await expect(pending).rejects.toThrow('invalid response');
		expect(worker.terminate).toHaveBeenCalledOnce();
	}
});
it('reports constructor, postMessage and runtime errors without fallback', async () => {
	await expect(
		createWorkerEditor(() => {
			throw new Error('CSP blocked');
		})(new Uint8Array([1]), [command]),
	).rejects.toThrow('CSP blocked');
	const worker = fake();
	vi.mocked(worker.postMessage).mockImplementation(() => {
		throw new Error('transfer failed');
	});
	await expect(createWorkerEditor(() => worker)(new Uint8Array([1]), [command])).rejects.toThrow(
		'transfer failed',
	);
	expect(worker.terminate).toHaveBeenCalledOnce();
	const other = fake(),
		pending = createWorkerEditor(() => other)(new Uint8Array([1]), [command]);
	other.onerror?.({ message: 'Crashed' } as ErrorEvent);
	await expect(pending).rejects.toThrow('Crashed');
});
it('enforces source and worker-output ceilings', async () => {
	const factory = vi.fn(fake);
	await expect(
		createWorkerEditor(factory)(new Uint8Array(32 * 1024 * 1024 + 1), [command]),
	).rejects.toThrow('32 MiB');
	expect(factory).not.toHaveBeenCalled();
	const worker = fake(),
		pending = createWorkerEditor(() => worker)(new Uint8Array([1]), [command]);
	worker.onmessage?.({
		data: { ...response(), bytes: new Uint8Array(32 * 1024 * 1024 + 1) },
	} as MessageEvent);
	await expect(pending).rejects.toThrow('invalid response');
});
it('rejects unbounded commands before worker construction and strips unknown properties', async () => {
	const factory = vi.fn(fake),
		editor = createWorkerEditor(factory);
	await expect(
		editor(new Uint8Array([1]), [{ ...command, text: 'x'.repeat(1_000_001) }]),
	).rejects.toThrow('limit');
	await expect(
		editor(
			new Uint8Array([1]),
			Array.from({ length: 1001 }, () => command),
		),
	).rejects.toThrow('1000');
	await expect(
		editor(new Uint8Array([1]), [{ ...command, pageId: 'x'.repeat(257) }]),
	).rejects.toThrow('Invalid');
	expect(factory).not.toHaveBeenCalled();
	const pending = editor(new Uint8Array([1]), [{ ...command, extra: () => {} } as typeof command]);
	const worker = factory.mock.results[0]!.value;
	expect(request(worker).edits[0]).not.toHaveProperty('extra');
	worker.onmessage?.({ data: response() } as MessageEvent);
	await pending;
});

it('bounds and snapshots geometry commands without cloning arbitrary extras', async () => {
	const worker = fake(),
		factory = vi.fn(() => worker),
		editor = createWorkerEditor(factory);
	await expect(
		editor(new Uint8Array([1]), [{ type: 'move-shape', pageId: '1', shapeId: '2', x: NaN, y: 1 }]),
	).rejects.toThrow('Invalid');
	expect(factory).not.toHaveBeenCalled();
	const move = {
		type: 'move-shape' as const,
		pageId: '1',
		shapeId: '2',
		x: -2,
		y: 3,
		extra: () => {},
	};
	const pending = editor(new Uint8Array([1]), [
		move,
		{
			type: 'create-rectangle',
			pageId: '1',
			shapeId: '3',
			x: 1,
			y: 2,
			width: 3,
			height: 4,
			text: 'Rectangle',
		},
	]);
	move.x = 99;
	const sent = request(worker);
	expect(sent.edits[0]).toEqual({ type: 'move-shape', pageId: '1', shapeId: '2', x: -2, y: 3 });
	expect(sent.edits[1]).toMatchObject({ type: 'create-rectangle', text: 'Rectangle' });
	worker.onmessage?.({ data: response() } as MessageEvent);
	await pending;
});
it("sends the host's byte and URL fonts with each edit, and the fork sends them too (#446)", async () => {
	const workers = [fake(), fake()];
	const factory = vi.fn(() => workers.shift()!);
	const shared = new Uint8Array([9, 0, 1, 0, 0, 7]);
	const data = shared.subarray(1, 5);
	let fonts: { family: string; data?: Uint8Array; src?: string }[] = [
		{ family: 'Acme', data },
		{ family: 'Hosted', src: 'https://fonts.host.example/hosted.woff2' },
		{ family: 'Bad"Name', data },
	];
	const edit = createWorkerEditor(factory, 20_000, () => fonts as never);
	const first = workers[0]!;
	const pending = edit(new Uint8Array([1]), [command]);
	await vi.waitFor(() => expect(first.postMessage).toHaveBeenCalledOnce());
	const sent = request(first);
	const transfer = vi.mocked(first.postMessage).mock.calls[0]![1];
	expect(sent.fonts?.files.map((file) => file.family)).toEqual(['Acme', 'Hosted']);
	const bytes = (sent.fonts!.files[0] as { data: Uint8Array }).data;
	// A right-sized copy of the file alone, transferred with the drawing.
	expect([...bytes]).toEqual([0, 1, 0, 0]);
	expect(bytes.buffer.byteLength).toBe(4);
	expect(transfer).toEqual([sent.bytes, bytes.buffer]);
	expect(sent.fonts?.advances).toEqual([]);
	first.onmessage?.({ data: response() } as MessageEvent);
	await pending;

	// The live preview's editor carries the option as it is at its edit.
	fonts = [];
	const preview = edit.fork!();
	const second = workers[0]!;
	const previewing = preview(new Uint8Array([1]), [command]);
	expect(request(second).fonts).toBeUndefined();
	second.onmessage?.({ data: response() } as MessageEvent);
	await previewing;
});
it("measures the characters the worker asks for in the host's FontFace, and answers (#446)", async () => {
	const face = { family: 'Host Face', status: 'loaded', load: () => Promise.resolve() };
	const context = {
		font: '',
		measureText: (text: string) => ({
			width: [...text].length * 0.6 * Number(/(\d+)px/.exec(context.font)![1]),
		}),
	};
	vi.stubGlobal('document', {
		fonts: { has: (value: unknown) => value === face },
		createElement: () => ({ getContext: () => context }),
	});
	try {
		const worker = fake();
		const edit = createWorkerEditor(
			() => worker,
			20_000,
			() => [face] as never,
		);
		const pending = edit(new Uint8Array([1]), [command]);
		await vi.waitFor(() => expect(worker.postMessage).toHaveBeenCalledOnce());
		expect(request(worker).fonts?.advances).toHaveLength(4);
		// The worker found text the request did not measure.
		worker.onmessage?.({ data: { needs: ['Ж', '\u{1F600}'] } } as MessageEvent);
		await vi.waitFor(() => expect(worker.postMessage).toHaveBeenCalledTimes(2));
		const [answer, transfer] = vi.mocked(worker.postMessage).mock.calls[1]!;
		expect(transfer).toEqual([]);
		const tables = (answer as EditWorkerAdvances).advances;
		expect(tables.map(({ bold, italic }) => [bold, italic])).toHaveLength(4);
		expect(tables[0]!.widths).toEqual({
			Ж: expect.closeTo(0.6, 9),
			'\u{1F600}': expect.closeTo(0.6, 9),
		});
		// It is still the same edit, which then completes.
		worker.onmessage?.({ data: response() } as MessageEvent);
		await expect(pending).resolves.toMatchObject({ bytes: new Uint8Array([2]) });
	} finally {
		vi.unstubAllGlobals();
	}
});
