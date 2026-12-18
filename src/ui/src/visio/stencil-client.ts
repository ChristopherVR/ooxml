import type { VisioStencilEdit, VisioStencilFile, VisioStencilSave } from 'ooxml-core/visio';
import { requestIsolated } from './isolated-request';
import type { StencilWorkerRequest, StencilWorkerResponse } from './stencil-worker-request';

type Response<K extends StencilWorkerRequest['type']> = Extract<StencilWorkerResponse, { type: K }>;

async function requestStencil<K extends StencilWorkerRequest['type']>(
	request: Extract<StencilWorkerRequest, { type: K }>,
): Promise<Response<K>['value']>;
async function requestStencil(
	request: StencilWorkerRequest,
): Promise<Uint8Array | VisioStencilFile | VisioStencilSave> {
	// Headless DOM consumers and hosts without Worker support still use the bounded reader.
	if (typeof Worker === 'undefined') {
		const { processStencilRequest } = await import('./stencil-worker-request');
		const result = await processStencilRequest(request);
		return result.value;
	}
	const worker = new Worker(new URL('./stencil-worker.js', import.meta.url), { type: 'module' });
	const failed = 'The Visio stencil worker failed.';
	const data = await requestIsolated<StencilWorkerResponse>(worker, request, {
		timeout: 'The stencil exceeded the isolated editing time limit.',
		failed,
	});
	if (data.type === 'error') throw new Error(data.message);
	if (data.type !== request.type || !('value' in data)) throw new Error(failed);
	return data.value;
}

export const readStencil = (source: Uint8Array) => requestStencil<'read'>({ type: 'read', source });
export const createStencil = () => requestStencil<'create'>({ type: 'create' });
export const editStencil = (source: Uint8Array, edit?: VisioStencilEdit) =>
	requestStencil<'edit'>({ type: 'edit', source, ...(edit ? { edit } : {}) });
