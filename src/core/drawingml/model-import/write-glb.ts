import type { PrimitiveBuilder } from './primitive-builder';
import {
	MODEL_IMPORT_LIMITS,
	srgbToLinear,
	tooLarge,
	type SourceMaterial,
	type SourceModel,
} from './source-model';

const GLB_HEADER = 0x46546c67;
const JSON_CHUNK = 0x4e4f534a;
const BINARY_CHUNK = 0x004e4942;
const FLOAT = 5126;
const UNSIGNED_SHORT = 5123;
const UNSIGNED_INT = 5125;
const VERTEX_BUFFER = 34962;
const INDEX_BUFFER = 34963;

const GREY = srgbToLinear(0.8);
/** The look of a part whose file gives it none: light grey, neither metal nor mirror. */
const DEFAULT_MATERIAL: SourceMaterial = { color: [GREY, GREY, GREY, 1] };
/** Under colours of its own, a part takes them unchanged. */
const COLORED_MATERIAL: SourceMaterial = { color: [1, 1, 1, 1] };

interface Accessor {
	bufferView: number;
	componentType: number;
	count: number;
	type: 'SCALAR' | 'VEC2' | 'VEC3' | 'VEC4';
	normalized?: true;
	min?: number[];
	max?: number[];
}

/** Writes a GLB 2.0 that holds its buffer and pictures itself (Khronos glTF 2.0, chapter 4). */
export function writeGlb(
	name: string,
	model: SourceModel,
	primitives: readonly PrimitiveBuilder[],
): Uint8Array {
	const views: { buffer: 0; byteOffset: number; byteLength: number; target?: number }[] = [];
	const chunks: Uint8Array[] = [];
	const accessors: Accessor[] = [];
	const materials: object[] = [];
	const textureIndex = new Map<number, number>();
	const images: object[] = [];
	/** The image of each picture: several textures may show one. */
	const imageIndex = new Map<Uint8Array, number>();
	const textures: object[] = [];
	const samplers: object[] = [];
	let size = 0;

	const total =
		primitives.reduce((sum, primitive) => sum + primitive.byteLength, 0) +
		[...new Set(model.textures.map(({ bytes }) => bytes))].reduce(
			(sum, bytes) => sum + bytes.length,
			0,
		);
	if (total > MODEL_IMPORT_LIMITS.bytes) tooLarge('The converted model is too large.');

	const addView = (array: ArrayBufferView, target?: number): number => {
		const bytes = new Uint8Array(array.buffer, array.byteOffset, array.byteLength);
		views.push({
			buffer: 0,
			byteOffset: size,
			byteLength: bytes.length,
			...(target ? { target } : {}),
		});
		chunks.push(bytes);
		size += Math.ceil(bytes.length / 4) * 4;
		return views.length - 1;
	};
	const addTexture = (source: number): number => {
		const known = textureIndex.get(source);
		if (known !== undefined) return known;
		const { bytes, mimeType, wrapU, wrapV } = model.textures[source]!;
		let image = imageIndex.get(bytes);
		if (image === undefined) {
			image = images.push({ bufferView: addView(bytes), mimeType }) - 1;
			imageIndex.set(bytes, image);
		}
		samplers.push({ magFilter: 9729, minFilter: 9987, wrapS: wrapU, wrapT: wrapV });
		textures.push({ source: image, sampler: samplers.length - 1 });
		textureIndex.set(source, textures.length - 1);
		return textures.length - 1;
	};
	const materialKeys = new Map<string, number>();
	const addMaterial = (index: number, colored: boolean): number => {
		const key = `${index}/${colored}`;
		const known = materialKeys.get(key);
		if (known !== undefined) return known;
		const source = model.materials[index] ?? (colored ? COLORED_MATERIAL : DEFAULT_MATERIAL);
		materials.push(materialJson(source, addTexture));
		materialKeys.set(key, materials.length - 1);
		return materials.length - 1;
	};

	const meshPrimitives = primitives.map((primitive) => {
		const count = primitive.vertexCount;
		const { normals, uvs, colors } = primitive.layout;
		const vertices = primitive.vertices();
		const attribute = (offset: number, width: 2 | 3) => {
			const values = column(vertices, primitive.stride, offset, width);
			accessors.push({
				bufferView: addView(values, VERTEX_BUFFER),
				componentType: FLOAT,
				count,
				type: `VEC${width}`,
				...(offset ? {} : bounds(values)),
			});
			return accessors.length - 1;
		};
		let offset = 0;
		const attributes: Record<string, number> = { POSITION: attribute(offset, 3) };
		offset += 3;
		if (normals) {
			attributes['NORMAL'] = attribute(offset, 3);
			offset += 3;
		}
		if (uvs) {
			attributes['TEXCOORD_0'] = attribute(offset, 2);
			offset += 2;
		}
		let translucent = false;
		if (colors) {
			const values = shortColors(vertices, primitive.stride, offset);
			for (let i = 3; i < values.length && !translucent; i += 4) translucent = values[i]! < 65535;
			accessors.push({
				bufferView: addView(values, VERTEX_BUFFER),
				componentType: UNSIGNED_SHORT,
				normalized: true,
				count,
				type: 'VEC4',
			});
			attributes['COLOR_0'] = accessors.length - 1;
		}
		const long = count > 65535;
		const indices = primitive.indices.view();
		accessors.push({
			bufferView: addView(long ? indices : Uint16Array.from(indices), INDEX_BUFFER),
			componentType: long ? UNSIGNED_INT : UNSIGNED_SHORT,
			count: indices.length,
			type: 'SCALAR',
		});
		const material = addMaterial(primitive.material, colors);
		if (translucent) Object.assign(materials[material]!, { alphaMode: 'BLEND' });
		return { attributes, indices: accessors.length - 1, material };
	});

	return assemble(
		{
			asset: { version: '2.0', generator: 'ooxml-core' },
			scene: 0,
			scenes: [{ nodes: [0] }],
			nodes: [{ mesh: 0, name }],
			meshes: [{ name, primitives: meshPrimitives }],
			materials,
			...(textures.length ? { textures, images, samplers } : {}),
			accessors,
			bufferViews: views,
			buffers: [{ byteLength: size }],
		},
		chunks,
		size,
	);
}

function materialJson(source: SourceMaterial, addTexture: (index: number) => number): object {
	const { name, color, emissive, metallic, roughness, texture } = source;
	return {
		...(name ? { name } : {}),
		pbrMetallicRoughness: {
			baseColorFactor: color,
			metallicFactor: metallic ?? 0,
			roughnessFactor: roughness ?? 0.8,
			...(texture === undefined ? {} : { baseColorTexture: { index: addTexture(texture) } }),
		},
		...(emissive?.some((value) => value > 0) ? { emissiveFactor: emissive } : {}),
		...(color[3] < 1 ? { alphaMode: 'BLEND' } : {}),
		// These formats leave the back of a face to the program, and many files mix the windings.
		doubleSided: true,
	};
}

function column(
	vertices: Float32Array,
	stride: number,
	offset: number,
	width: number,
): Float32Array {
	const count = vertices.length / stride;
	const values = new Float32Array(count * width);
	for (let i = 0; i < count; i++)
		for (let part = 0; part < width; part++)
			values[i * width + part] = vertices[i * stride + offset + part]!;
	return values;
}

function shortColors(vertices: Float32Array, stride: number, offset: number): Uint16Array {
	const count = vertices.length / stride;
	const values = new Uint16Array(count * 4);
	for (let i = 0; i < count; i++)
		for (let part = 0; part < 4; part++) {
			const channel = Math.min(1, Math.max(0, vertices[i * stride + offset + part]!));
			values[i * 4 + part] = Math.round(channel * 65535);
		}
	return values;
}

function bounds(values: Float32Array): { min: number[]; max: number[] } {
	const min = [Infinity, Infinity, Infinity];
	const max = [-Infinity, -Infinity, -Infinity];
	for (let i = 0; i < values.length; i++) {
		const axis = i % 3;
		if (values[i]! < min[axis]!) min[axis] = values[i]!;
		if (values[i]! > max[axis]!) max[axis] = values[i]!;
	}
	return { min, max };
}

function assemble(json: object, chunks: readonly Uint8Array[], size: number): Uint8Array {
	const text = new TextEncoder().encode(JSON.stringify(json));
	const jsonSize = Math.ceil(text.length / 4) * 4;
	const glb = new Uint8Array(28 + jsonSize + size);
	if (glb.length > MODEL_IMPORT_LIMITS.bytes) tooLarge('The converted model is too large.');
	const view = new DataView(glb.buffer);
	[GLB_HEADER, 2, glb.length, jsonSize, JSON_CHUNK].forEach((word, i) =>
		view.setUint32(i * 4, word, true),
	);
	glb.fill(0x20, 20, 20 + jsonSize);
	glb.set(text, 20);
	view.setUint32(20 + jsonSize, size, true);
	view.setUint32(24 + jsonSize, BINARY_CHUNK, true);
	let at = 28 + jsonSize;
	for (const chunk of chunks) {
		glb.set(chunk, at);
		at += Math.ceil(chunk.length / 4) * 4;
	}
	return glb;
}
