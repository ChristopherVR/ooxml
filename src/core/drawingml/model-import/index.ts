// Turning 3D models of other formats into the self-contained GLB 2.0 that Office files embed:
// Wavefront OBJ (with its MTL and pictures), STL, PLY and 3MF. An entry of its own
// (`ooxml-core/drawingml/model-import`), loaded when someone picks such a file. Nothing here opens
// a path or an address that a model names: it reads the bytes it is given and nothing else.
import { glbProblem } from '../glb-import';
import { buildPrimitives } from './build-primitives';
import { glbSize } from './glb-size';
import { readThreeMf } from './read-3mf';
import { readObj } from './read-obj';
import { readPly } from './read-ply';
import { readStl } from './read-stl';
import {
	MODEL_IMPORT_LIMITS,
	ModelImportError,
	tooLarge,
	type ImportLosses,
	type ModelFile,
	type SourceModel,
} from './source-model';
import { writeGlb } from './write-glb';

export { ModelImportError, MODEL_IMPORT_LIMITS } from './source-model';
export type { ImportLosses, ModelFile, ModelImportErrorCode } from './source-model';

const MODEL_EXTENSIONS = ['glb', 'obj', 'stl', 'ply', '3mf'];
/** What may be picked beside an OBJ. */
const COMPANION_EXTENSIONS = ['mtl', 'png', 'jpg', 'jpeg'];

export interface ImportedModel {
	/** The name of the model file among the picked ones. */
	readonly name: string;
	readonly glb: Uint8Array;
	/**
	 * `meterPerModelUnit` for the scene of the drawing: it makes the longest side one metre, which
	 * the default camera frames, whatever the size of the model.
	 */
	readonly metersPerModelUnit: number;
	readonly losses: Readonly<ImportLosses>;
}

const extensionOf = (name: string): string => name.slice(name.lastIndexOf('.') + 1).toLowerCase();

/**
 * Converts the one model among `files` to GLB 2.0: metres, y up, centred on the origin, with its
 * colours, materials and pictures inside. A GLB is checked and passed through unchanged. Throws
 * {@link ModelImportError}.
 */
export async function importModel(files: readonly ModelFile[]): Promise<ImportedModel> {
	const models = files.filter(({ name }) => MODEL_EXTENSIONS.includes(extensionOf(name)));
	const companions = files.filter(({ name }) => COMPANION_EXTENSIONS.includes(extensionOf(name)));
	const [file] = models;
	const extension = file && extensionOf(file.name);
	if (
		!file ||
		models.length > 1 ||
		models.length + companions.length !== files.length ||
		(companions.length && extension !== 'obj') ||
		companions.length > MODEL_IMPORT_LIMITS.textures
	)
		throw new ModelImportError('unsupported', 'Pick one GLB, OBJ, STL, PLY or 3MF model.');
	if (files.reduce((sum, { bytes }) => sum + bytes.length, 0) > MODEL_IMPORT_LIMITS.bytes)
		tooLarge('The model is too large.');

	const losses: ImportLosses = { materials: false, geometry: false };
	const { name, bytes } = file;
	if (extension === 'glb') {
		const problem = glbProblem(bytes);
		if (problem === 'too-large') tooLarge('The model has too many parts.');
		if (problem) throw new ModelImportError('damaged', 'Expected a self-contained GLB 2.0 model.');
		return finish(name, bytes, losses);
	}
	let model: SourceModel;
	if (extension === 'obj') model = readObj(bytes, companions, losses);
	else if (extension === 'stl') model = readStl(bytes, losses);
	else if (extension === 'ply') model = readPly(bytes, losses);
	else model = await readThreeMf(bytes, losses);
	const stem = name.slice(0, name.lastIndexOf('.')).slice(0, 255);
	return finish(name, writeGlb(stem, model, buildPrimitives(model)), losses);
}

function finish(name: string, glb: Uint8Array, losses: ImportLosses): ImportedModel {
	return { name, glb, metersPerModelUnit: 1 / (glbSize(glb) ?? 1), losses };
}
