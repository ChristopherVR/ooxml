import { editVsdx, parseVsdx, type VisioDocument, type VisioDocumentCache } from 'ooxml-core/visio';
import type { EditWorkerAdvances, EditWorkerRequest } from './worker-editor';
import { installBrowserTextMeasurer, runMeasured } from './text-measurer';
import { convertVisioMetafile } from './worker-metafile';
import { createHostFonts, hostFontsSettled } from '../fonts/host-fonts';
import type { FaceAdvances, WorkerFonts } from './worker-fonts';
import { editedDocument, limitEditedShapes } from './edit-shape-limit';

/**
 * The host's fonts the request carries (`worker-fonts.ts`): byte and URL entries join this
 * worker's own font set, where its canvas measures with them, and the page's advances for its
 * `FontFace` entries go to the measurer, which is returned. Requests with host fonts use a
 * fresh worker so its font registrations cannot affect another edit.
 */
async function useHostFonts(scope: DedicatedWorkerGlobalScope, fonts: WorkerFonts | undefined) {
	if (fonts?.files.length && scope.fonts) {
		const registered = createHostFonts(scope.fonts, { announce: false });
		void registered.set(fonts.files);
		await hostFontsSettled(registered);
	}
	return fonts ? installBrowserTextMeasurer(fonts.advances) : undefined;
}

/**
 * The shapes of a drawing this worker keeps for an edit that changes nothing. The model of a larger
 * one would take memory the next edit needs, and the page has it already.
 */
const KEPT_SHAPES = 2000;
/**
 * The shapes of a drawing this worker stays for. A larger one leaves hundreds of megabytes here,
 * which the browser frees only when the worker ends, and a new worker edits it as fast.
 */
const STAYS_SHAPES = 5000;
/**
 * The time an edit has here: what the page allows this worker (20 seconds, `worker-editor.ts`),
 * less the time to read the result back and send it.
 */
const EDIT_MS = 15_000;

export function createEditWorkerHandler(worker: DedicatedWorkerGlobalScope) {
	let last: { bytes: Uint8Array; document: VisioDocument } | undefined;
	const documentCache: VisioDocumentCache = {};
	/** Answers the page's reply to `{ needs }` (characters the page's advances lacked). */
	let reply: ((advances: readonly FaceAdvances[]) => void) | undefined;
	const ask = (needs: string[]) =>
		new Promise<readonly FaceAdvances[]>((resolve) => {
			reply = resolve;
			worker.postMessage({ needs });
		});
	return async (data: EditWorkerRequest | EditWorkerAdvances): Promise<void> => {
		if (data.kind === 'font-advances') {
			reply?.(Array.isArray(data.advances) ? data.advances : []);
			reply = undefined;
			return;
		}
		try {
			const source = new Uint8Array(data.bytes);
			const previous = last && sameBytes(last.bytes, source) ? last : undefined;
			if (!previous) delete documentCache.entry;
			// Keep font measurements bounded to one request even when the worker is reused.
			installBrowserTextMeasurer();
			const measurer = await useHostFonts(worker, data.fonts);
			const result = await runMeasured(
				() => editVsdx(source, data.edits, { limits: { maxRuntimeMs: EDIT_MS } }),
				measurer,
				ask,
			);
			const document =
				previous && sameBytes(previous.bytes, result.bytes)
					? previous.document
					: (result.changedParts.length ? editedDocument : limitEditedShapes)(
							await parseVsdx(result.bytes, {
								metafileConverter: convertVisioMetafile,
								documentCache,
							}),
						);
			// A caller may terminate the worker any time. Host fonts still use a disposable worker, and
			// none of their state lives past this result. The converted metafiles and bitmaps stay in
			// the cache of the document, so the next edit does not convert them again.
			const shapes = document.pages.reduce((sum, page) => sum + page.shapes.length, 0);
			const keepAlive = !data.fonts && shapes <= STAYS_SHAPES;
			last =
				keepAlive && shapes <= KEPT_SHAPES ? { bytes: result.bytes.slice(), document } : undefined;
			worker.postMessage({ ok: true, ...result, document, keepAlive }, [result.bytes.buffer]);
		} catch (cause) {
			worker.postMessage({
				ok: false,
				message: cause instanceof Error ? cause.message : String(cause),
				code:
					cause && typeof cause === 'object' && 'code' in cause && typeof cause.code === 'string'
						? cause.code
						: undefined,
			});
		}
	};
}

const sameBytes = (a: Uint8Array, b: Uint8Array): boolean => {
	if (a === b) return true;
	const len = a.length;
	if (len !== b.length) return false;
	let i = 0;
	if ((a.byteOffset & 3) === 0 && (b.byteOffset & 3) === 0 && len >= 4) {
		const words = len >>> 2;
		const ua = new Uint32Array(a.buffer, a.byteOffset, words);
		const ub = new Uint32Array(b.buffer, b.byteOffset, words);
		for (let w = 0; w < words; w++) {
			if (ua[w] !== ub[w]) return false;
		}
		i = words << 2;
	}
	for (; i < len; i++) {
		if (a[i] !== b[i]) return false;
	}
	return true;
};
