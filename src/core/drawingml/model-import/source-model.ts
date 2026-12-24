/**
 * What every model reader produces and the GLB writer takes: triangles that index shared tables of
 * positions, normals, texture coordinates and colours, in the units and axes of the source file.
 */

export type ModelImportErrorCode =
	/** Not a model this module reads, or a set of files that is not one model. */
	| 'unsupported'
	/** The file does not follow its format, or holds a number that is not finite. */
	| 'damaged'
	/** The file, or the model it would become, is over a limit in `MODEL_IMPORT_LIMITS`. */
	| 'too-large'
	/** The file is well formed and holds no surface (a point cloud, for example). */
	| 'empty';

export class ModelImportError extends Error {
	constructor(
		readonly code: ModelImportErrorCode,
		message: string,
	) {
		super(message);
		this.name = 'ModelImportError';
	}
}

export const damaged = (message: string): never => {
	throw new ModelImportError('damaged', message);
};
export const tooLarge = (message: string): never => {
	throw new ModelImportError('too-large', message);
};

/** Ceilings for untrusted models. They bound memory and time, and are above everyday models. */
export const MODEL_IMPORT_LIMITS = {
	/** All picked files together, and the finished GLB. */
	bytes: 32 * 1024 * 1024,
	/** Vertices, normals, texture coordinates or colours in one table. */
	vertices: 4_000_000,
	/** Triangles in the finished model, every repeated component counted. */
	triangles: 2_000_000,
	materials: 4096,
	/** Pictures given with an OBJ, or textures named by a 3MF. */
	textures: 64,
	/** Characters on one line of a text format. */
	lineLength: 1024 * 1024,
	/** Uncompressed bytes of a 3MF package. */
	packageBytes: 256 * 1024 * 1024,
	/** Objects, components, build items and property groups a 3MF declares, used or not. */
	declarations: 65_536,
	/** Components inside components of a 3MF. */
	componentDepth: 32,
	/** Objects placed by a 3MF build, components included. */
	placements: 20_000,
} as const;

/** One file the user picked. */
export interface ModelFile {
	readonly name: string;
	readonly bytes: Uint8Array;
}

/** What the source has and the GLB does not: a reader sets one, and the picker tells the user. */
export interface ImportLosses {
	/** Colours, textures or material properties that were missing, unreadable or unsupported. */
	materials: boolean;
	/** Curves, lines, points or other geometry that is not a polygon. */
	geometry: boolean;
}

/** Linear red, green, blue and alpha, each 0 to 1. */
export type LinearColor = readonly [number, number, number, number];

export interface SourceTexture {
	readonly bytes: Uint8Array;
	readonly mimeType: 'image/png' | 'image/jpeg';
	/** glTF sampler wrap modes: repeat, mirrored repeat or clamp to edge. */
	readonly wrapU: 10497 | 33648 | 33071;
	readonly wrapV: 10497 | 33648 | 33071;
}

export interface SourceMaterial {
	readonly name?: string;
	readonly color: LinearColor;
	readonly emissive?: readonly [number, number, number];
	readonly metallic?: number;
	readonly roughness?: number;
	/** Index into `SourceModel.textures`. */
	readonly texture?: number;
	/** `uv * scale + offset`, taken before v is turned the glTF way. */
	readonly uvTransform?: readonly [
		scaleU: number,
		scaleV: number,
		offsetU: number,
		offsetV: number,
	];
}

/** Tables are flat; every `corner*` array has three entries for each triangle, -1 for none. */
export interface SourceMesh {
	readonly positions: Float64Array;
	readonly corners: Uint32Array;
	/** Unit or unnormalised xyz. Used only where the mesh is placed without a transform. */
	readonly normals?: Float32Array;
	readonly cornerNormals?: Int32Array;
	/** v runs up from the bottom edge, as OBJ and 3MF have it; the GLB turns it round. */
	readonly uvs?: Float32Array;
	readonly cornerUvs?: Int32Array;
	/** Linear RGBA. */
	readonly colors?: Float32Array;
	readonly cornerColors?: Int32Array;
	/** One entry for each triangle, an index into `SourceModel.materials`, -1 for the default. */
	readonly materials?: Int32Array;
}

/**
 * An affine transform for row vectors, as 3MF writes it: `x' = x*m0 + y*m3 + z*m6 + m9`, and so on.
 */
export type SourceTransform = readonly number[];

export interface SourceModel {
	readonly placements: readonly { mesh: SourceMesh; transform?: SourceTransform }[];
	readonly materials: readonly SourceMaterial[];
	readonly textures: readonly SourceTexture[];
	readonly metresPerUnit: number;
	readonly up: 'y' | 'z';
}

/** The linear value of an sRGB channel from 0 to 1 (IEC 61966-2-1). */
export function srgbToLinear(value: number): number {
	const channel = Math.min(1, Math.max(0, value));
	return channel <= 0.04045 ? channel / 12.92 : ((channel + 0.055) / 1.055) ** 2.4;
}
