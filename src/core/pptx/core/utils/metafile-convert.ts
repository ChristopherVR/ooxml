import { crc32 } from '../../../digest/crc32';

type ConvertMetafileToDataUrl = typeof import('emf-converter').convertMetafileToDataUrl;

/**
 * Converts an EMF or WMF picture to a data URL, loading `emf-converter` on first use.
 *
 * Most decks have no metafile pictures, and the converter is one of the largest modules
 * the pptx area reaches, so a static import would make every consumer download it.
 */
export const convertMetafileToDataUrl: ConvertMetafileToDataUrl = async (...args) => {
	const { convertMetafileToDataUrl: convert } = await import('emf-converter');
	return convert(...args);
};

const MAX_PREVIEWS = 64;
const MAX_PREVIEW_BYTES = 16 * 1024 * 1024;

interface CachedPreview {
	source: Uint8Array;
	result: Promise<string | null>;
	size: number;
}

const previews = new Map<string, CachedPreview>();
let retainedBytes = 0;
let loadedFonts: WeakRef<FontFace>[] = [];

function syncPreviewFonts(): boolean {
	const workerFonts: unknown = Reflect.get(globalThis, 'fonts');
	const fonts =
		globalThis.document?.fonts ??
		(typeof FontFaceSet !== 'undefined' && workerFonts instanceof FontFaceSet
			? workerFonts
			: undefined);
	if (!fonts) return true;

	// Browser canvas uses the available fonts. Track loaded faces, including fonts the
	// host adds or removes directly, without extending their lifetime after removal.
	const faces = Array.from(fonts).filter((face) => face.status === 'loaded');
	const stable = fonts.status === 'loaded';
	if (
		!stable ||
		faces.length !== loadedFonts.length ||
		!faces.every((face, index) => face === loadedFonts[index]?.deref())
	) {
		previews.clear();
		retainedBytes = 0;
		loadedFonts = faces.map((face) => new WeakRef(face));
	}
	return stable;
}

function forgetPreview(key: string, preview: CachedPreview): void {
	if (previews.get(key) !== preview) return;
	previews.delete(key);
	retainedBytes -= preview.size;
}

function trimPreviews(): void {
	for (const [key, preview] of previews) {
		if (previews.size <= MAX_PREVIEWS && retainedBytes <= MAX_PREVIEW_BYTES) break;
		forgetPreview(key, preview);
	}
}

/** Reuse default PNG previews across archive paths and handlers in this runtime. */
export function convertMetafilePreview(buffer: ArrayBuffer): Promise<string | null> {
	const bytes = new Uint8Array(buffer);
	if (bytes.length >= MAX_PREVIEW_BYTES || !syncPreviewFonts()) {
		return convertMetafileToDataUrl(buffer);
	}

	const key = `${bytes.length}:${crc32(bytes)}`;
	const cached = previews.get(key);
	if (cached) {
		// A CRC collision must never return another image or bypass conversion checks.
		if (!bytes.every((byte, index) => byte === cached.source[index])) {
			return convertMetafileToDataUrl(buffer);
		}
		previews.delete(key);
		previews.set(key, cached);
		return cached.result;
	}

	const source = bytes.slice();
	const result = convertMetafileToDataUrl(source.buffer).then(
		(url) => {
			syncPreviewFonts();
			if (previews.get(key) !== preview) return url;
			// Account for up to two bytes per character, in addition to the input copy.
			const size = source.length + (url?.length ?? 0) * 2;
			if (!url || size > MAX_PREVIEW_BYTES) {
				forgetPreview(key, preview);
			} else {
				retainedBytes += size - preview.size;
				preview.size = size;
				trimPreviews();
			}
			return url;
		},
		(error: unknown) => {
			forgetPreview(key, preview);
			throw error;
		},
	);
	const preview = { source, result, size: source.length };
	previews.set(key, preview);
	retainedBytes += preview.size;
	trimPreviews();
	return result;
}
