import { snapshotEdits } from 'ooxml-core/visio/ui';
export { snapshotEdits } from 'ooxml-core/visio/ui';
import type { VisioDocument, VisioEdit } from 'ooxml-core/visio';
import type { EditDiagnostic } from 'ooxml-core/visio/ui';
import { EDIT_TOOK_TOO_LONG, MAX_INPUT_BYTES } from 'ooxml-core/visio/ui';
import type { HostFontsOption } from '../fonts/host-font-keys';
import type { FaceAdvances, WorkerFonts } from './worker-fonts';
export interface EditWorkerRequest {
	kind: 'edit';
	bytes: ArrayBuffer;
	edits: readonly VisioEdit[];
	/** The host's fonts, so the edit measures text with them (`worker-fonts.ts`). */
	fonts?: WorkerFonts;
}
/** The page's answer to the worker's `{ needs }`: advances for more characters (`worker-fonts.ts`). */
export interface EditWorkerAdvances {
	kind: 'font-advances';
	advances: readonly FaceAdvances[];
}
export interface EditTransactionResult {
	bytes: Uint8Array;
	document: VisioDocument;
	changedParts: readonly string[];
	diagnostics: readonly EditDiagnostic[];
}
export type CancellableEditor = ((
	bytes: Uint8Array,
	edits: readonly VisioEdit[],
) => Promise<EditTransactionResult>) & {
	cancel?: () => void;
	/** A second editor with the same worker and fonts (a live preview's, so it never cancels this). */
	fork?: () => CancellableEditor;
};
export interface EditWorkerLike {
	onmessage: ((event: MessageEvent) => void) | null;
	onerror: ((event: ErrorEvent) => void) | null;
	postMessage(message: EditWorkerRequest | EditWorkerAdvances, transfer: Transferable[]): void;
	terminate(): void;
}
const EDIT_WORKER_IDLE_MS = 15_000;

/**
 * An editor that keeps a successful worker briefly for another edit. Cancellation, failure
 * and host fonts end the worker.
 */
export function createWorkerEditor(
	factory?: () => EditWorkerLike,
	timeoutMs = 20_000,
	fonts?: () => HostFontsOption,
): CancellableEditor {
	const create =
		factory ??
		(() => {
			if (typeof Worker === 'undefined')
				throw new Error('Editing requires browser worker support.');
			return new Worker(new URL('./parse-worker.js', import.meta.url), { type: 'module' });
		});
	let cancel: (() => void) | undefined;
	let warm: EditWorkerLike | undefined;
	let idle: ReturnType<typeof setTimeout> | undefined;
	const release = (): void => {
		clearTimeout(idle);
		const worker = warm;
		warm = undefined;
		worker?.terminate();
	};
	const edit: CancellableEditor = (bytes, edits) => {
		cancel?.();
		if (bytes.byteLength > MAX_INPUT_BYTES)
			return Promise.reject(new Error('This viewer accepts files up to 32 MiB.'));
		let commands: VisioEdit[];
		try {
			commands = snapshotEdits(edits);
		} catch (error) {
			return Promise.reject(error);
		}
		const copy = Uint8Array.from(bytes);
		const host = fonts?.();
		if (host?.length) release();
		const prepared = host?.length
			? import('./worker-fonts').then(
					(module) => module.workerFonts(host, commands, globalThis.document),
					() => undefined,
				)
			: undefined;
		return new Promise((resolve, reject) => {
			let worker: EditWorkerLike;
			try {
				clearTimeout(idle);
				worker = warm ?? create();
				warm = undefined;
			} catch (error) {
				reject(error);
				return;
			}
			let settled = false;
			const finish = (error?: Error, result?: EditTransactionResult, keepAlive = false) => {
				if (settled) return;
				settled = true;
				clearTimeout(timer);
				cancel = undefined;
				try {
					worker.onmessage = null;
					worker.onerror = null;
					if (keepAlive && !host?.length) {
						warm = worker;
						idle = setTimeout(release, EDIT_WORKER_IDLE_MS);
					} else worker.terminate();
				} catch (cause) {
					error ??= cause instanceof Error ? cause : new Error(String(cause));
				}
				if (error) reject(error);
				else resolve(result!);
			};
			const timer = setTimeout(
				() => finish(Object.assign(new Error(EDIT_TOOK_TOO_LONG), { code: 'LIMIT_RUNTIME' })),
				timeoutMs,
			);
			cancel = () => finish(new DOMException('The diagram edit was cancelled.', 'AbortError'));
			worker.onerror = (event) =>
				finish(new Error(event.message || 'The Visio edit worker failed.'));
			worker.onmessage = (event) => {
				try {
					const value = event.data;
					if (value && typeof value === 'object' && 'needs' in value && !('ok' in value)) {
						// Characters in a host FontFace the request did not measure: the page measures them.
						const advances = host?.length
							? import('./worker-fonts').then(
									(module) => module.topUpAdvances(host, value.needs, globalThis.document),
									() => [],
								)
							: Promise.resolve([]);
						void advances.then((found) => {
							if (settled) return;
							try {
								worker.postMessage({ kind: 'font-advances', advances: found }, []);
							} catch (cause) {
								finish(cause instanceof Error ? cause : new Error(String(cause)));
							}
						});
						return;
					}
					if (
						value?.ok === true &&
						value.bytes instanceof Uint8Array &&
						value.bytes.byteLength <= MAX_INPUT_BYTES &&
						value.document &&
						Array.isArray(value.changedParts) &&
						value.changedParts.length <= 1000 &&
						value.changedParts.every(
							(part: unknown) => typeof part === 'string' && part.length <= 4096,
						) &&
						Array.isArray(value.diagnostics) &&
						value.diagnostics.length <= 1000 &&
						value.diagnostics.every(
							(note: unknown) =>
								!!note &&
								typeof note === 'object' &&
								'code' in note &&
								typeof note.code === 'string' &&
								note.code.length <= 256 &&
								'message' in note &&
								typeof note.message === 'string' &&
								note.message.length <= 4096,
						)
					)
						finish(undefined, value as EditTransactionResult, value.keepAlive === true);
					else {
						const error = new Error(
							value?.code === 'LIMIT_RUNTIME'
								? EDIT_TOOK_TOO_LONG
								: typeof value?.message === 'string' && value.message.length <= 4096
									? value.message
									: 'The Visio edit worker returned an invalid response.',
						);
						if (typeof value?.code === 'string' && value.code.length <= 256)
							Object.assign(error, { code: value.code });
						finish(error);
					}
				} catch (cause) {
					finish(cause instanceof Error ? cause : new Error(String(cause)));
				}
			};
			const post = (hostFonts?: WorkerFonts) => {
				if (settled) return;
				try {
					const transfer: Transferable[] = [copy.buffer];
					for (const file of hostFonts?.files ?? [])
						if ('data' in file) transfer.push(file.data.buffer);
					const request: EditWorkerRequest = { kind: 'edit', bytes: copy.buffer, edits: commands };
					if (hostFonts) request.fonts = hostFonts;
					worker.postMessage(request, transfer);
				} catch (cause) {
					finish(cause instanceof Error ? cause : new Error(String(cause)));
				}
			};
			if (prepared) void prepared.then(post);
			else post();
		});
	};
	edit.cancel = () => {
		cancel?.();
		release();
	};
	edit.fork = () => createWorkerEditor(factory, timeoutMs, fonts);
	return edit;
}
