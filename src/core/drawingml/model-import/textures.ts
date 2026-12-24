import { inspectRasterImageStructure } from '../raster-image';
import {
	MODEL_IMPORT_LIMITS,
	type ImportLosses,
	type ModelFile,
	type SourceTexture,
} from './source-model';

/** Textures of 4096 and 8192 pixels a side are common, and nothing decodes them here. */
const TEXTURE_LIMITS = {
	maxImageBytes: MODEL_IMPORT_LIMITS.bytes,
	maxPixels: 8192 * 8192,
	maxDimension: 16384,
};

/** The last part of a path written with either slash, in lower case. */
export const baseName = (path: string): string =>
	path
		.slice(Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\')) + 1)
		.trim()
		.toLowerCase();

/** The picture as a glTF texture; undefined, and a loss, for one that is not a sound PNG or JPEG. */
export function readTexture(
	bytes: Uint8Array | undefined,
	losses: ImportLosses,
	wrap: Pick<SourceTexture, 'wrapU' | 'wrapV'>,
): SourceTexture | undefined {
	if (bytes)
		try {
			const { mimeType } = inspectRasterImageStructure(bytes, TEXTURE_LIMITS);
			if (mimeType !== 'image/gif') return { bytes, mimeType, ...wrap };
		} catch {
			// Reported below: the part keeps its plain colour.
		}
	losses.materials = true;
	return undefined;
}

/** Finds a file by the name at the end of `path`. The folders in it are never followed. */
export const pickedFile = (files: readonly ModelFile[], path: string): ModelFile | undefined => {
	const name = baseName(path);
	return name ? files.find((file) => baseName(file.name) === name) : undefined;
};
