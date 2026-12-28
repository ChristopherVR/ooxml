import { MAX_INPUT_BYTES } from 'ooxml-core/visio/ui';
import {
	loadVisio,
	VisioPackageError,
	type ParseVsdxOptions,
	type VisioDocument,
	type VisioPackageLimits,
} from 'ooxml-core/visio';

/** Check before reading a Blob or copying bytes for the worker. */
export function assertLoadSize(byteLength: number, limits?: Partial<VisioPackageLimits>): void {
	const max = limits?.maxInputBytes ?? MAX_INPUT_BYTES;
	if (!Number.isFinite(max) || max <= 0)
		throw new VisioPackageError('INVALID_LIMITS', 'Package limits must be finite positive numbers');
	if (byteLength > max)
		throw new VisioPackageError(
			'LIMIT_INPUT',
			max === MAX_INPUT_BYTES
				? 'This viewer accepts files up to 32 MiB.'
				: `Visio input exceeds the configured limit of ${max} bytes.`,
		);
}

export type CancellableParser = ((
	bytes: Uint8Array | ArrayBuffer,
	options?: Pick<ParseVsdxOptions, 'limits'>,
) => Promise<VisioDocument>) & {
	cancel?: () => void;
	/**
	 * Reads only the pages `pageIds`: the document lists just those pages and leaves out what is
	 * not per page (see `ParseVsdxOptions.pages`). Merge it with `mergeVisioPages`.
	 */
	pages?: (bytes: Uint8Array | ArrayBuffer, pageIds: readonly string[]) => Promise<VisioDocument>;
	/** Releases the worker kept between page reads (and the styles, themes and masters it holds). */
	dispose?: () => void;
};
/** What a parse worker receives: the package, or the package and the pages to read. */
export type ParseWorkerRequest =
	| ArrayBuffer
	| {
			bytes: ArrayBuffer;
			pages?: string[];
			limits?: Partial<VisioPackageLimits>;
			/** The heap the read may count on, where the browser tells its pages (`workerHeapLimit`). */
			heapLimit?: number;
	  };
/** The 4 GiB in which Chromium keeps the heap of a page and those of its workers together. */
const SHARED_HEAP = 4096 * 1024 * 1024;
/**
 * The heap a worker of this page has: a worker gets the page's limit, which Chromium tells only the
 * page, and what the page left of the space they share. Undefined where nothing is told.
 */
export function workerHeapLimit(
	memory = (globalThis.performance as Performance & { memory?: Partial<Record<string, number>> })
		?.memory,
): number | undefined {
	const limit = Math.min(
		memory?.jsHeapSizeLimit ?? NaN,
		SHARED_HEAP - (memory?.usedJSHeapSize ?? 0),
	);
	return limit > 0 ? limit : undefined;
}
export interface WorkerLike {
	onmessage: ((event: MessageEvent) => void) | null;
	onerror: ((event: ErrorEvent) => void) | null;
	postMessage(message: ParseWorkerRequest, transfer: Transferable[]): void;
	terminate(): void;
}
export type WorkerFactory = () => WorkerLike;

/**
 * One disposable worker per document prevents old parses and long CPU tasks from occupying the UI.
 * Reading some pages of the drawing already open is the exception: the worker that did it stays
 * for the next such read (the shared drawing changes often), so it reads the styles, themes and
 * masters once while their parts stay the same. A whole read, a failure, a timeout, a cancel or
 * `dispose` ends it.
 */
export function createWorkerParser(factory?: WorkerFactory, timeoutMs = 15_000): CancellableParser {
	if (!factory && typeof Worker === 'undefined') return loadVisio;
	const create =
		factory ??
		(() => new Worker(new URL('./parse-worker.js', import.meta.url), { type: 'module' }));
	let cancel: (() => void) | undefined;
	let warm: WorkerLike | undefined;
	const release = (): void => {
		const worker = warm;
		warm = undefined;
		if (!worker) return;
		worker.onmessage = null;
		worker.onerror = null;
		worker.terminate();
	};
	const run = async (
		bytes: Uint8Array | ArrayBuffer,
		pages: readonly string[] | undefined,
		limits?: Partial<VisioPackageLimits>,
	): Promise<VisioDocument> => {
		cancel?.();
		if (!pages) release();
		assertLoadSize(bytes.byteLength, limits);
		return new Promise((resolve, reject) => {
			let worker: WorkerLike;
			try {
				worker = warm ?? create();
				warm = undefined;
			} catch (error) {
				reject(error);
				return;
			}
			let settled = false;
			const finish = (error?: Error, document?: VisioDocument) => {
				if (settled) return;
				settled = true;
				clearTimeout(timer);
				worker.onmessage = null;
				worker.onerror = null;
				cancel = undefined;
				if (!error && pages) warm = worker;
				else worker.terminate();
				if (error) reject(error);
				else resolve(document!);
			};
			const timer = setTimeout(
				() =>
					finish(
						new Error(
							`The diagram exceeded the ${timeoutMs / 1000}-second isolated parsing limit.`,
						),
					),
				timeoutMs,
			);
			cancel = () =>
				finish(new DOMException('The diagram load was superseded or cancelled.', 'AbortError'));
			worker.onmessage = (event) => {
				const result = event.data as { ok?: boolean; document?: VisioDocument; message?: string };
				if (result.ok && result.document) finish(undefined, result.document);
				else
					finish(
						new Error(result.message ?? 'The Visio parser worker returned an invalid response.'),
					);
			};
			worker.onerror = (event) =>
				finish(new Error(event.message || 'The Visio parser worker failed.'));
			try {
				const copy =
					bytes instanceof Uint8Array ? Uint8Array.from(bytes) : new Uint8Array(bytes.slice(0));
				const heapLimit = workerHeapLimit();
				const request =
					pages || limits || heapLimit
						? {
								bytes: copy.buffer,
								...(pages && { pages: [...pages] }),
								...(limits && { limits }),
								...(heapLimit && { heapLimit }),
							}
						: copy.buffer;
				worker.postMessage(request, [copy.buffer]);
			} catch (cause) {
				finish(cause instanceof Error ? cause : new Error(String(cause)));
			}
		});
	};
	/** The memory budget the host set for the drawing, which reading its pages again keeps to. */
	let hostHeap: Partial<VisioPackageLimits> | undefined;
	const parse: CancellableParser = (bytes, options) => {
		const maxXmlHeapBytes = options?.limits?.maxXmlHeapBytes;
		hostHeap = maxXmlHeapBytes === undefined ? undefined : { maxXmlHeapBytes };
		return run(bytes, undefined, options?.limits);
	};
	parse.pages = (bytes, pageIds) => run(bytes, pageIds, hostHeap);
	parse.cancel = () => cancel?.();
	parse.dispose = () => {
		cancel?.();
		release();
	};
	return parse;
}
