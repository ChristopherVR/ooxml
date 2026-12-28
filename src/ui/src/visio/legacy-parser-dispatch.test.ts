import { fixture, shape } from '../../../core/visio/test-fixtures';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createVsdx, parseVsdx, type VisioDocument } from 'ooxml-core/visio';
import { ViewerController } from './controller';
import { createWorkerParser } from './worker-parser';
import type { EditWorkerRequest } from './worker-editor';
import { demoDocument } from 'ooxml-core/visio/ui';

const { loadVisio, convertMetafileToSvgTree } = vi.hoisted(() => ({
	loadVisio: vi.fn(),
	convertMetafileToSvgTree: vi.fn(),
}));
vi.mock('ooxml-core/visio', async (importOriginal) => ({
	...(await importOriginal<object>()),
	loadVisio,
}));
vi.mock('ooxml-core/visio/load', () => ({ loadVisio }));
vi.mock('emf-converter', () => ({ convertMetafileToSvgTree }));
afterEach(() => {
	vi.unstubAllGlobals();
	loadVisio.mockReset();
});
const sources = [
	{ format: 'vsdx' as const, bytes: new Uint8Array([0x50, 0x4b, 3, 4]) },
	{ format: 'vsd' as const, bytes: new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]) },
];
function scene(format: VisioDocument['format']): VisioDocument {
	return { ...structuredClone(demoDocument), format };
}

describe('unified legacy parser dispatch', () => {
	// Signature-shaped inputs exercise routing, not either codec's binary fidelity.
	it.each(sources)(
		'uses loadVisio for default controller and workerless $format parsing',
		async ({ format, bytes }) => {
			vi.stubGlobal('Worker', undefined);
			const document = scene(format);
			loadVisio.mockResolvedValue(document);
			const controller = new ViewerController();
			try {
				await controller.load(bytes);
				expect(controller.state.document).toBe(document);
				expect(loadVisio.mock.calls[0]?.[0]).toEqual(bytes);
				expect(loadVisio.mock.calls[0]?.[0]).not.toBe(bytes);
				const parser = createWorkerParser();
				expect(parser).toBe(loadVisio);
				await expect(parser(bytes)).resolves.toBe(document);
				expect(loadVisio).toHaveBeenCalledTimes(2);
				expect(controller.state.edit.sourceAvailable).toBe(format === 'vsdx');
			} finally {
				controller.destroy();
			}
		},
	);

	it('dispatches both worker formats through loadVisio with the metafile converter and reports failures', async () => {
		const worker: {
			onmessage: ((event: MessageEvent<ArrayBuffer | EditWorkerRequest>) => Promise<void>) | null;
			postMessage: ReturnType<typeof vi.fn>;
			importScripts: () => void;
		} = { onmessage: null, postMessage: vi.fn(), importScripts: () => {} };
		vi.stubGlobal('self', worker);
		await import('./parse-worker');
		expect(worker.onmessage).toBeTypeOf('function');
		for (const { format, bytes } of sources) {
			const document = scene(format);
			loadVisio.mockResolvedValueOnce(document);
			await worker.onmessage!({ data: bytes.buffer } as MessageEvent<ArrayBuffer>);
			expect(loadVisio).toHaveBeenLastCalledWith(bytes.buffer, {
				metafileConverter: expect.any(Function),
			});
			// The worker loads the decoder on first use and delegates to it.
			const options = loadVisio.mock.lastCall?.[1] as {
				metafileConverter: (...args: unknown[]) => Promise<unknown>;
			};
			convertMetafileToSvgTree.mockResolvedValueOnce('tree');
			await expect(options.metafileConverter('emf')).resolves.toBe('tree');
			expect(convertMetafileToSvgTree).toHaveBeenLastCalledWith('emf');
			expect(worker.postMessage).toHaveBeenLastCalledWith({ ok: true, document });
		}
		loadVisio.mockRejectedValueOnce(new Error('bounded legacy input rejected'));
		await worker.onmessage!({ data: new ArrayBuffer(1) } as MessageEvent<ArrayBuffer>);
		expect(worker.postMessage).toHaveBeenLastCalledWith({
			ok: false,
			message: 'bounded legacy input rejected',
		});
		expect(loadVisio).toHaveBeenCalledTimes(3);
		expect(worker.postMessage).toHaveBeenCalledTimes(3);

		const created = await createVsdx();
		await worker.onmessage!(
			new MessageEvent<EditWorkerRequest>('message', {
				data: {
					kind: 'edit',
					bytes: Uint8Array.from(created).buffer,
					edits: [
						{
							type: 'create-rectangle',
							pageId: '0',
							shapeId: '1',
							x: 2,
							y: 3,
							width: 1,
							height: 1,
						},
					],
				},
			}),
		);
		const edited = worker.postMessage.mock.lastCall?.[0];
		expect(edited).toMatchObject({ ok: true, keepAlive: true });
		expect(edited.document).toEqual(await parseVsdx(edited.bytes));
		expect(edited.document.pages[0].shapes.map(({ id }: { id: string }) => id)).toEqual(['1']);
		await worker.onmessage!(
			new MessageEvent<EditWorkerRequest>('message', {
				data: { kind: 'edit', bytes: Uint8Array.from(edited.bytes).buffer, edits: [] },
			}),
		);
		const noOp = worker.postMessage.mock.lastCall?.[0];
		expect(noOp).toMatchObject({ ok: true, keepAlive: true, changedParts: [] });
		expect(noOp.document).toBe(edited.document);

		// A large drawing leaves its memory to the next edit: the worker is not kept for it.
		const large = await fixture({
			pages: [
				{
					id: '0',
					contents: `<Shapes>${Array.from({ length: 5001 }, (_, at) => shape(String(at + 1), '')).join('')}</Shapes>`,
				},
			],
		});
		await worker.onmessage!(
			new MessageEvent<EditWorkerRequest>('message', {
				data: { kind: 'edit', bytes: Uint8Array.from(large).buffer, edits: [] },
			}),
		);
		expect(worker.postMessage.mock.lastCall?.[0]).toMatchObject({ ok: true, keepAlive: false });
	});
});
