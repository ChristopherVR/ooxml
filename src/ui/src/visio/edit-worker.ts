import { convertMetafileToSvgTree } from 'emf-converter';
import { editVsdx, parseVsdx } from 'ooxml-core/visio';
import type { EditWorkerAdvances, EditWorkerRequest } from './worker-editor';
import { installBrowserTextMeasurer, runMeasured } from './text-measurer';
import { visioWorkerScope } from './worker-scope';
import { createHostFonts, hostFontsSettled } from '../fonts/host-fonts';
import type { FaceAdvances, WorkerFonts } from './worker-fonts';

/**
 * The host's fonts the request carries (`worker-fonts.ts`): byte and URL entries join this
 * worker's own font set, where its canvas measures with them, and the page's advances for its
 * `FontFace` entries go to the measurer, which is returned. The worker serves one edit, so
 * nothing is removed.
 */
async function useHostFonts(scope: DedicatedWorkerGlobalScope, fonts: WorkerFonts | undefined) {
	if (fonts?.files.length && scope.fonts) {
		const registered = createHostFonts(scope.fonts, { announce: false });
		void registered.set(fonts.files);
		await hostFontsSettled(registered);
	}
	return fonts ? installBrowserTextMeasurer(fonts.advances) : undefined;
}

const worker = visioWorkerScope;
if (worker) {
	// Shapes that size themselves from their text are measured with this browser's fonts when the
	// core's own tables do not cover them.
	installBrowserTextMeasurer();
	/** Answers the page's reply to `{ needs }` (characters the page's advances lacked). */
	let reply: ((advances: readonly FaceAdvances[]) => void) | undefined;
	const ask = (needs: string[]) =>
		new Promise<readonly FaceAdvances[]>((resolve) => {
			reply = resolve;
			worker.postMessage({ needs });
		});
	worker.onmessage = async (event: MessageEvent<EditWorkerRequest | EditWorkerAdvances>) => {
		if (event.origin && event.origin !== worker.location.origin) return;
		const data = event.data;
		if (!('bytes' in data)) {
			reply?.(Array.isArray(data.advances) ? data.advances : []);
			reply = undefined;
			return;
		}
		try {
			const measurer = await useHostFonts(worker, data.fonts);
			const result = await runMeasured(() => editVsdx(data.bytes, data.edits), measurer, ask);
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
