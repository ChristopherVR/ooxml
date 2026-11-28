import { convertMetafileToSvgTree } from 'emf-converter';
import { editVsdx, parseVsdx } from 'ooxml-core/visio';
import type { EditWorkerRequest } from './worker-editor';
import { installBrowserTextMeasurer } from './text-measurer';
import { visioWorkerScope } from './worker-scope';
import { createHostFonts, hostFontsSettled } from '../fonts/host-fonts';
import type { WorkerFonts } from './worker-fonts';

/**
 * The host's fonts the request carries (`worker-fonts.ts`): byte and URL entries join this
 * worker's own font set, where its canvas measures with them, and the page's advances for its
 * `FontFace` entries go to the measurer. The worker serves one edit, so nothing is removed.
 */
async function useHostFonts(scope: DedicatedWorkerGlobalScope, fonts: WorkerFonts | undefined) {
	if (fonts?.files.length && scope.fonts) {
		const registered = createHostFonts(scope.fonts, { announce: false });
		void registered.set(fonts.files);
		await hostFontsSettled(registered);
	}
	if (fonts) installBrowserTextMeasurer(fonts.advances);
}

const worker = visioWorkerScope;
if (worker) {
	// Shapes that size themselves from their text are measured with this browser's fonts when the
	// core's own tables do not cover them.
	installBrowserTextMeasurer();
	worker.onmessage = async (event: MessageEvent<EditWorkerRequest>) => {
		if (event.origin && event.origin !== worker.location.origin) return;
		try {
			await useHostFonts(worker, event.data.fonts);
			const result = await editVsdx(event.data.bytes, event.data.edits);
			const document = await parseVsdx(result.bytes, {
				metafileConverter: convertMetafileToSvgTree,
			});
			worker.postMessage({ ok: true, ...result, document }, [result.bytes.buffer]);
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
