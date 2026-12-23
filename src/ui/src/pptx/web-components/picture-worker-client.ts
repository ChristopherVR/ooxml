import { MAX_PICTURE_EDIT_BYTES, readPictureRasterHeader } from 'ooxml-core/pptx';
import { pictureRasterDataMime, pictureSvgDataMime } from './picture-raster-data-url';
import type { PictureWorkerRequest, PictureWorkerResult } from './picture-worker-protocol';

function decodePictureDataUrl(url: string, svg: boolean): Blob | undefined {
	const mime = svg ? pictureSvgDataMime(url) : pictureRasterDataMime(url);
	if (!mime) return undefined;
	const payloadStart = url.indexOf(',') + 1;
	if (url.length - payloadStart > Math.ceil(MAX_PICTURE_EDIT_BYTES / 3) * 4) {
		throw new Error('Picture exceeds the byte limit');
	}
	const binary = atob(url.slice(payloadStart));
	if (binary.length > MAX_PICTURE_EDIT_BYTES) {
		throw new Error('Picture exceeds the byte limit');
	}
	const bytes = new Uint8Array(binary.length);
	for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
	return new Blob([bytes], { type: mime });
}

/** Only local URLs minted for file content are accepted; an SVG only when `svg` asks for one. */
export async function localPictureBlob(
	url: string,
	signal: AbortSignal,
	svg = false,
): Promise<Blob> {
	signal.throwIfAborted();
	const fromData = decodePictureDataUrl(url, svg);
	if (fromData) return fromData;
	if (!/^blob:[^\s]+$/u.test(url)) throw new Error('Picture source is not a local raster');
	let parsed: URL;
	try {
		parsed = new URL(url);
	} catch {
		throw new Error('Picture source is not a local raster');
	}
	if (parsed.protocol !== 'blob:') throw new Error('Picture source is not a local raster');
	const origin = globalThis.location?.origin;
	if (origin && origin !== 'null' && parsed.origin !== origin) {
		throw new Error('Picture source is not a local raster');
	}
	const response = await fetch(parsed.href, { signal });
	if (!response.ok) throw new Error('Picture is unavailable');
	const blob = await response.blob();
	if (blob.size > MAX_PICTURE_EDIT_BYTES) throw new Error('Picture exceeds the byte limit');
	return blob;
}

export function pictureDataUrl(blob: Blob): Promise<string> {
	if (blob.size > MAX_PICTURE_EDIT_BYTES)
		return Promise.reject(new Error('Picture exceeds the byte limit'));
	return new Promise((resolve, reject) => {
		const reader = new FileReader();
		reader.onload = () =>
			typeof reader.result === 'string' ? resolve(reader.result) : reject(reader.error);
		reader.onerror = () => reject(reader.error);
		reader.readAsDataURL(blob);
	});
}

export function createPictureWorker(signal: AbortSignal) {
	const worker = new Worker(new URL('./picture-worker.mjs', import.meta.url), { type: 'module' });
	let closed = false;
	const close = () => {
		closed = true;
		worker.terminate();
	};
	const send = (request: PictureWorkerRequest): Promise<PictureWorkerResult> =>
		new Promise((resolve, reject) => {
			signal.throwIfAborted();
			if (closed) {
				reject(new Error('Picture processing is unavailable'));
				return;
			}
			const end = (result?: PictureWorkerResult) => {
				clearTimeout(timeout);
				worker.onmessage = null;
				worker.onerror = null;
				signal.removeEventListener('abort', abort);
				if (result && result.kind !== 'error') resolve(result);
				else reject(new Error('Cannot process picture'));
			};
			const abort = () => {
				close();
				end();
			};
			const timeout = setTimeout(abort, 30_000);
			signal.addEventListener('abort', abort, { once: true });
			worker.onmessage = (event: MessageEvent<PictureWorkerResult>) => end(event.data);
			worker.onerror = abort;
			worker.postMessage(request);
		});
	return {
		send,
		async open(blob: Blob) {
			if (blob.size > MAX_PICTURE_EDIT_BYTES) throw new Error('Picture exceeds the byte limit');
			const bytes = await blob.arrayBuffer();
			const header = readPictureRasterHeader(bytes);
			if (!header) throw new Error('Picture type or dimensions are unsupported');
			const source = blob.slice(0, blob.size, header.type);
			const result = await send({ kind: 'open', source, header });
			if (result.kind !== 'opened') throw new Error('Cannot open picture');
			return { ...result, source };
		},
		close,
		/** Closed by `close()`, or by a timeout, abort or worker error, after which `send` rejects. */
		get closed() {
			return closed;
		},
	};
}
