import { growingFloat32, growingFloat64, growingInt32, growingUint32 } from './grow';
import { MaterialLibrary, restOfLine } from './read-mtl';
import { smoothNormals } from './smooth-normals';
import {
	damaged,
	MODEL_IMPORT_LIMITS,
	srgbToLinear,
	type ImportLosses,
	type ModelFile,
	type SourceMesh,
	type SourceModel,
} from './source-model';
import { finiteNumber, lineWords, textLines, wholeNumber } from './text-lines';
import { pickedFile } from './textures';
import { polygonBudget, triangulate } from './triangulate';

const { triangles: MAX_TRIANGLES, vertices: MAX_VERTICES } = MODEL_IMPORT_LIMITS;
/** Free-form curves and surfaces, lines, points and calls to other files. */
const OTHER_GEOMETRY = new Set(['l', 'p', 'curv', 'curv2', 'surf', 'vp', 'call', 'csh']);

/**
 * Reads the polygons of a Wavefront OBJ, with the material libraries and pictures picked beside
 * it. The format names neither a unit nor an up axis: numbers are taken as metres, y up, the axes
 * glTF has. A file it names is looked up by its last name among `files` and nowhere else.
 */
export function readObj(
	bytes: Uint8Array,
	files: readonly ModelFile[],
	losses: ImportLosses,
): SourceModel {
	const library = new MaterialLibrary(files, losses);
	const reader = new ObjReader(library, losses);
	const libraries = new Set<ModelFile>();
	let text = new TextDecoder().decode(bytes);
	// A backslash at the end of a line joins the next one to it.
	if (text.includes('\\')) text = text.replace(/\\\r?\n/g, ' ');
	for (const line of textLines(text)) {
		const words = lineWords(line);
		const keyword = words[0]?.toLowerCase();
		if (!keyword || keyword.startsWith('#')) continue;
		if (keyword === 'mtllib') {
			// One name with spaces, or several names.
			const whole = pickedFile(files, restOfLine(line));
			const found = whole ? [whole] : words.slice(1).map((name) => pickedFile(files, name));
			for (const file of found) {
				if (!file) losses.materials = true;
				else if (!libraries.has(file)) {
					libraries.add(file);
					library.read(file.bytes);
				}
			}
		} else reader.line(keyword, words, line);
	}
	return {
		placements: [{ mesh: reader.mesh() }],
		materials: library.materials,
		textures: library.textures,
		metresPerUnit: 1,
		up: 'y',
	};
}

class ObjReader {
	readonly #positions = growingFloat64(MAX_VERTICES * 3, 'vertices');
	readonly #colors = growingFloat32(MAX_VERTICES * 4, 'colours');
	readonly #normals = growingFloat32(MAX_VERTICES * 3, 'normals');
	readonly #uvs = growingFloat32(MAX_VERTICES * 2, 'texture coordinates');
	readonly #corners = growingUint32(MAX_TRIANGLES * 3, 'triangles');
	readonly #cornerUvs = growingInt32(MAX_TRIANGLES * 3, 'triangles');
	readonly #cornerNormals = growingInt32(MAX_TRIANGLES * 3, 'triangles');
	readonly #materials = growingInt32(MAX_TRIANGLES, 'triangles');
	readonly #groups = growingInt32(MAX_TRIANGLES, 'triangles');
	readonly #budget = polygonBudget();
	#coloredVertices = 0;
	#material = -1;
	#smoothing = 0;

	constructor(
		private readonly library: MaterialLibrary,
		private readonly losses: ImportLosses,
	) {}

	line(keyword: string, allWords: readonly string[], line: string): void {
		const comment = line.includes('#') ? allWords.findIndex((word) => word.startsWith('#')) : -1;
		const words = comment < 0 ? allWords : allWords.slice(0, comment);
		switch (keyword) {
			case 'v':
				return this.#vertex(words);
			case 'vn':
				for (let i = 1; i <= 3; i++) this.#normals.push(finiteNumber(words[i]));
				return;
			case 'vt':
				this.#uvs.push(finiteNumber(words[1]));
				this.#uvs.push(words[2] === undefined ? 0 : finiteNumber(words[2]));
				return;
			case 'f':
			case 'fo':
				return this.#face(words);
			case 's': {
				const group = words[1]?.toLowerCase();
				if (!group || group === 'off') this.#smoothing = 0;
				// Some programs only turn it on.
				else this.#smoothing = group === 'on' ? 1 : wholeNumber(group) | 0;
				return;
			}
			case 'usemtl': {
				this.#material = this.library.indexOf(restOfLine(line));
				if (this.#material < 0) this.losses.materials = true;
				return;
			}
			default:
				if (OTHER_GEOMETRY.has(keyword)) this.losses.geometry = true;
		}
	}

	/** `v x y z`, `v x y z w`, or the widespread `v x y z red green blue`. */
	#vertex(words: readonly string[]): void {
		for (let i = 1; i <= 3; i++) this.#positions.push(finiteNumber(words[i]));
		const colored = words.length >= 7;
		if (colored) this.#coloredVertices++;
		for (let i = 4; i <= 6; i++)
			this.#colors.push(colored ? srgbToLinear(finiteNumber(words[i])) : 1);
		this.#colors.push(1);
	}

	#face(words: readonly string[]): void {
		if (words.length < 4) return void (this.losses.geometry = true);
		const positions: number[] = [];
		const uvs: number[] = [];
		const normals: number[] = [];
		for (let i = 1; i < words.length; i++) {
			const [position, uv, normal] = words[i]!.split('/', 3);
			positions.push(index(position, this.#positions.length / 3));
			uvs.push(uv ? index(uv, this.#uvs.length / 2) : -1);
			normals.push(normal ? index(normal, this.#normals.length / 3) : -1);
		}
		const complete = triangulate(positions, this.#positions.view(), this.#budget, (...corners) => {
			for (const corner of corners) {
				this.#corners.push(positions[corner]!);
				this.#cornerUvs.push(uvs[corner]!);
				this.#cornerNormals.push(normals[corner]!);
			}
			this.#materials.push(this.#material);
			this.#groups.push(this.#smoothing);
		});
		if (!complete) this.losses.geometry = true;
	}

	mesh(): SourceMesh {
		const positions = this.#positions.view();
		const corners = this.#corners.view();
		return {
			positions,
			corners,
			uvs: this.#uvs.view(),
			cornerUvs: this.#cornerUvs.view(),
			materials: this.#materials.view(),
			...smoothNormals(
				positions,
				corners,
				this.#groups.view(),
				this.#normals.view(),
				this.#cornerNormals.view(),
			),
			...(this.#coloredVertices
				? { colors: this.#colors.view(), cornerColors: new Int32Array(corners) }
				: {}),
		};
	}
}

/** Indices count from 1, or back from the newest with a minus. */
function index(word: string | undefined, count: number): number {
	const value = wholeNumber(word);
	const at = value < 0 ? count + value : value - 1;
	return at >= 0 && at < count ? at : damaged('A face names a vertex that is not there.');
}
