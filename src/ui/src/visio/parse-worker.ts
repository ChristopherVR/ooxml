import type { ParseVsdxOptions, VisioDocumentCache } from 'ooxml-core/visio';
import { defaultXmlHeapBytes, loadVisio } from 'ooxml-core/visio/load';
import { convertVisioMetafile } from './worker-metafile';
import type { ParseWorkerRequest } from './worker-parser';
import type { EditWorkerAdvances, EditWorkerRequest } from './worker-editor';
import { visioWorkerScope } from './worker-scope';
import { limitEditedShapes } from './edit-shape-limit';

/**
 * The limits of a read: the host's, and for memory the budget that suits the page's heap. An edit
 * keeps to a worker's own budget whatever a read may take, so a drawing past it opens read-only.
 */
export function readLimits({
	limits,
	heapLimit,
}: Pick<Exclude<ParseWorkerRequest, ArrayBuffer>, 'limits' | 'heapLimit'>): Pick<
	ParseVsdxOptions,
	'limits' | 'editXmlHeapBytes'
> {
	const maxXmlHeapBytes =
		limits?.maxXmlHeapBytes ?? (heapLimit ? defaultXmlHeapBytes(heapLimit) : undefined);
	if (maxXmlHeapBytes === undefined) return limits ? { limits } : {};
	return { limits: { ...limits, maxXmlHeapBytes }, editXmlHeapBytes: defaultXmlHeapBytes() };
}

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
							...readLimits(request),
						});
			// A read of some pages leaves out what is said of the whole drawing.
			const pages = !(request instanceof ArrayBuffer) && request.pages;
			worker.postMessage({ ok: true, document: pages ? document : limitEditedShapes(document) });
		} catch (cause) {
			worker.postMessage({
				ok: false,
				message: cause instanceof Error ? cause.message : String(cause),
			});
		}
	};
