import type JSZip from 'jszip';
import { asciiLowerCase } from '../../opc/ascii-lower-case';
import { resolvePartPath } from '../../opc/relationships';
import { openZip } from '../../opc/zip-limits';
import { decodeXmlBytes } from '../../xml/decode';
import {
	damaged,
	MODEL_IMPORT_LIMITS,
	ModelImportError,
	tooLarge,
	type ImportLosses,
	type SourceMaterial,
	type SourceMesh,
	type SourceModel,
	type SourceTexture,
	type SourceTransform,
} from './source-model';
import { readTexture } from './textures';
import { readThreeMfPart, type ObjectReference, type ThreeMfPart } from './threemf-part';
import { ThreeMfResources } from './threemf-resources';
import { walkXml } from './walk-xml';

const MODEL_RELATIONSHIP = 'http://schemas.microsoft.com/3dmanufacturing/2013/01/3dmodel';

/**
 * Reads a 3D Manufacturing Format package: the objects its build places, in the unit it names and
 * with z up, as the core specification has it. Paths are looked up inside the package only.
 */
export async function readThreeMf(bytes: Uint8Array, losses: ImportLosses): Promise<SourceModel> {
	const source = new PackageParts(
		await openZip(bytes, {
			label: '3MF',
			maxInputBytes: MODEL_IMPORT_LIMITS.bytes,
			maxEntryBytes: MODEL_IMPORT_LIMITS.packageBytes,
			maxTotalBytes: MODEL_IMPORT_LIMITS.packageBytes,
			createError: (message) => new ModelImportError('too-large', message),
			createOpenError: () => new ModelImportError('damaged', 'The 3MF is not a ZIP package.'),
		}),
	);
	const resources = new ThreeMfResources();
	const parts = new Map<string, ThreeMfPart>();
	const load = async (path: string): Promise<ThreeMfPart> => {
		const key = asciiLowerCase(path);
		const known = parts.get(key);
		if (known) return known;
		const xml = (await source.text(path)) ?? damaged('A model part of the 3MF is missing.');
		const part = readThreeMfPart(xml, resources, losses);
		parts.set(key, part);
		return part;
	};
	const rootPath = await modelPartPath(source);
	const root = await load(rootPath);

	const placements: { mesh: SourceMesh; transform: SourceTransform }[] = [];
	let visits = 0;
	let triangles = 0;
	const place = async (
		from: string,
		{ objectId, path, transform }: ObjectReference,
		outer: SourceTransform | undefined,
		depth: number,
	): Promise<void> => {
		// Counted for every step, so components that only hold components cannot multiply unseen.
		if (++visits > MODEL_IMPORT_LIMITS.placements || depth > MODEL_IMPORT_LIMITS.componentDepth)
			tooLarge('The 3MF repeats or nests too many components.');
		const partPath = path ? resolvePartPath('', path) : from;
		const object =
			(await load(partPath)).objects.get(objectId) ?? damaged('A 3MF object is missing.');
		if (object.type === 'other') {
			// Helper shapes, which the specification keeps out of the build.
			losses.geometry = true;
			return;
		}
		const world = compose(transform, outer);
		if (object.mesh?.corners.length) {
			triangles += object.mesh.corners.length / 3;
			if (triangles > MODEL_IMPORT_LIMITS.triangles) tooLarge('The model has too many triangles.');
			placements.push({ mesh: object.mesh, transform: world });
		}
		for (const component of object.components) await place(partPath, component, world, depth + 1);
	};
	for (const item of root.items) await place(rootPath, item, undefined, 0);

	return {
		placements,
		...(await readTextures(source, resources, losses)),
		metresPerUnit: root.metresPerUnit,
		up: 'z',
	};
}

/** The entries of the package by part name, which compares without case. */
class PackageParts {
	readonly #entries = new Map<string, JSZip.JSZipObject>();

	constructor(zip: JSZip) {
		for (const entry of Object.values(zip.files))
			if (!entry.dir) this.#entries.set(asciiLowerCase(entry.name), entry);
	}

	async bytes(path: string): Promise<Uint8Array | undefined> {
		return this.#entries.get(asciiLowerCase(path))?.async('uint8array');
	}

	async text(path: string): Promise<string | undefined> {
		const bytes = await this.bytes(path);
		try {
			return bytes && decodeXmlBytes(bytes);
		} catch {
			return damaged('A part of the 3MF is not valid text.');
		}
	}
}

async function modelPartPath(source: PackageParts): Promise<string> {
	let target: string | undefined;
	walkXml(
		(await source.text('_rels/.rels')) ?? damaged('The package names no model.'),
		(element) => {
			if (element.local === 'Relationship' && element.attribute('Type') === MODEL_RELATIONSHIP)
				if (element.attribute('TargetMode') !== 'External') target ??= element.attribute('Target');
		},
		() => {},
	);
	return resolvePartPath('', target ?? damaged('The package names no model.'));
}

async function readTextures(
	source: PackageParts,
	resources: ThreeMfResources,
	losses: ImportLosses,
): Promise<{ materials: SourceMaterial[]; textures: SourceTexture[] }> {
	const textures: SourceTexture[] = [];
	const indices: (number | undefined)[] = [];
	const pictures = new Map<string, Uint8Array | undefined>();
	for (const reference of resources.textures) {
		const path = asciiLowerCase(resolvePartPath('', reference.path));
		if (!pictures.has(path)) pictures.set(path, await source.bytes(path));
		const bytes = pictures.get(path);
		const { wrapU, wrapV } = reference;
		const texture = readTexture(bytes, losses, { wrapU, wrapV });
		indices.push(texture && textures.push(texture) - 1);
	}
	const materials = resources.materials.map(({ texture, ...material }) => {
		const index = texture === undefined ? undefined : indices[texture];
		return index === undefined ? material : { ...material, texture: index };
	});
	return { materials, textures };
}

const IDENTITY: SourceTransform = [1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0];

/** `inner`, then `outer`, for row vectors. */
function compose(
	inner: SourceTransform = IDENTITY,
	outer: SourceTransform = IDENTITY,
): SourceTransform {
	const result: number[] = [];
	for (let row = 0; row < 4; row++)
		for (let column = 0; column < 3; column++) {
			let value = row === 3 ? outer[9 + column]! : 0;
			for (let i = 0; i < 3; i++) value += inner[row * 3 + i]! * outer[i * 3 + column]!;
			result.push(value);
		}
	return result;
}
