import {
	canEditRasterDimensions,
	convertMetafileToDataUrl,
	decodeTiffToPngBlob,
	readVectorOrTiffHeader,
} from 'ooxml-core/pptx';

import { localPictureBlob, pictureDataUrl } from './picture-worker-client';

const METAFILE_LIMITS = { maxWidth: 4096, maxHeight: 4096, maxCanvasDimension: 4096 };

export interface OwnFormatPicture {
	/** What the slide shows. */
	png: Blob;
	/** The chosen file, which the package keeps. */
	source: string;
	/** An EMF or WMF, which has no pixels of its own. */
	vector: boolean;
}

/** An EMF, WMF or TIFF file with a drawing of it; `undefined` for a file of another kind. */
export async function ownFormatPicture(
	file: Blob,
	signal: AbortSignal,
): Promise<OwnFormatPicture | undefined> {
	const bytes = await file.arrayBuffer();
	const header = readVectorOrTiffHeader(bytes);
	if (!header) return undefined;
	const vector = header.type !== 'image/tiff';
	let png: Blob | undefined;
	if (vector) {
		const url = await convertMetafileToDataUrl(bytes, {
			...METAFILE_LIMITS,
			timeoutMs: 10_000,
			signal,
		});
		png = url ? await localPictureBlob(url, signal) : undefined;
	} else {
		if (!canEditRasterDimensions(header.pixelWidth ?? 0, header.pixelHeight ?? 0))
			throw new Error('Picture dimensions are unsupported');
		png = await decodeTiffToPngBlob(bytes);
	}
	signal.throwIfAborted();
	if (!png) throw new Error('Cannot process picture');
	return { png, vector, source: await pictureDataUrl(file.slice(0, file.size, header.type)) };
}
