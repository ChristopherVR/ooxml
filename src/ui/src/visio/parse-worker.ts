import type { VisioDocumentCache } from 'ooxml-core/visio';
import { loadVisio } from 'ooxml-core/visio/load';
import { convertVisioMetafile } from './worker-metafile';
import type { ParseWorkerRequest } from './worker-parser';
import type { EditWorkerAdvances, EditWorkerRequest } from './worker-editor';
import { visioWorkerScope } from './worker-scope';

const worker = visioWorkerScope;
/** The styles, themes and masters of the last page read: this worker stays for the next one. */
const documentCache: VisioDocumentCache = {};
let editHandler: ReturnType<typeof import('./edit-worker').createEditWorkerHandler> | undefined;
if (worker)
	worker.onmessage = async (
		event: MessageEvent<ParseWorkerRequest | EditWorkerRequest | EditWorkerAdvances>,
	) => {
		if (event.origin && event.origin !== worker.location.origin) return;
		try {
			const request = event.data;
			if ('kind' in request) {
				if (request.kind === 'edit' && !editHandler) {
					const { createEditWorkerHandler } = await import('./edit-worker');
					editHandler = createEditWorkerHandler(worker);
				}
				await editHandler?.(request);
				return;
			}
			const document =
				request instanceof ArrayBuffer
					? await loadVisio(request, { metafileConverter: convertVisioMetafile })
					: await loadVisio(request.bytes, {
							metafileConverter: convertVisioMetafile,
							...(request.pages && { pages: request.pages, documentCache }),
							...(request.limits && { limits: request.limits }),
						});
			worker.postMessage({ ok: true, document });
		} catch (cause) {
			worker.postMessage({
				ok: false,
				message: cause instanceof Error ? cause.message : String(cause),
			});
		}
	};
