import JSZip from 'jszip';
import { importModel } from '../index';

export const encode = (text: string): Uint8Array => new TextEncoder().encode(text);

export const file = (name: string, content: string | Uint8Array) => ({
	name,
	bytes: typeof content === 'string' ? encode(content) : content,
});

interface Accessor {
	bufferView: number;
	componentType: 5123 | 5125 | 5126;
	count: number;
	type: 'SCALAR' | 'VEC2' | 'VEC3' | 'VEC4';
	min?: number[];
	max?: number[];
}

export interface GlbJson {
	asset: { version: string };
	meshes: {
		primitives: { attributes: Record<string, number>; indices: number; material: number }[];
	}[];
	materials: {
		name?: string;
		alphaMode?: string;
		emissiveFactor?: number[];
		pbrMetallicRoughness: {
			baseColorFactor: number[];
			metallicFactor: number;
			roughnessFactor: number;
			baseColorTexture?: { index: number };
		};
	}[];
	textures?: { source: number; sampler: number }[];
	images?: { bufferView: number; mimeType: string }[];
	samplers?: { wrapS: number; wrapT: number }[];
	accessors: Accessor[];
	bufferViews: { byteOffset: number; byteLength: number }[];
}

/** A GLB as a test reads it: the JSON, and each primitive with one row for each corner. */
export function readGlb(glb: Uint8Array) {
	const view = new DataView(glb.buffer, glb.byteOffset, glb.byteLength);
	const jsonSize = view.getUint32(12, true);
	const json = JSON.parse(new TextDecoder().decode(glb.subarray(20, 20 + jsonSize))) as GlbJson;
	const start = 28 + jsonSize;
	const rows = (index: number): number[][] => {
		const accessor = json.accessors[index]!;
		const width = { SCALAR: 1, VEC2: 2, VEC3: 3, VEC4: 4 }[accessor.type];
		const offset = start + json.bufferViews[accessor.bufferView]!.byteOffset;
		const read = (at: number) =>
			accessor.componentType === 5126
				? view.getFloat32(offset + at * 4, true)
				: accessor.componentType === 5125
					? view.getUint32(offset + at * 4, true)
					: view.getUint16(offset + at * 2, true);
		return Array.from({ length: accessor.count }, (_, row) =>
			Array.from({ length: width }, (_, i) => read(row * width + i)),
		);
	};
	const primitives = json.meshes[0]!.primitives.map((primitive) => {
		const order = rows(primitive.indices).map(([index]) => index!);
		const corners = Object.fromEntries(
			Object.entries(primitive.attributes).map(([name, accessor]) => {
				const values = rows(accessor);
				return [name, order.map((index) => values[index]!)];
			}),
		) as Record<string, number[][]>;
		return {
			corners,
			vertexCount: json.accessors[primitive.attributes['POSITION']!]!.count,
			material: json.materials[primitive.material]!,
		};
	});
	const image = (index: number) => {
		const { byteOffset, byteLength } = json.bufferViews[json.images![index]!.bufferView]!;
		return glb.subarray(start + byteOffset, start + byteOffset + byteLength);
	};
	return { json, primitives, image };
}

export async function convert(...files: ReturnType<typeof file>[]) {
	const model = await importModel(files);
	return { ...model, ...readGlb(model.glb) };
}

export const CORE = 'xmlns="http://schemas.microsoft.com/3dmanufacturing/core/2015/02"';
export const MATERIALS = 'xmlns:m="http://schemas.microsoft.com/3dmanufacturing/material/2015/02"';

/** A 3MF whose main part holds `model`, with any other parts by name. */
export async function threeMf(model: string, parts: Record<string, string | Uint8Array> = {}) {
	const zip = new JSZip();
	zip.file(
		'_rels/.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
			'<Relationship Id="r1" Target="/3D/3dmodel.model" Type="http://schemas.microsoft.com/3dmanufacturing/2013/01/3dmodel"/>' +
			'</Relationships>',
	);
	zip.file('3D/3dmodel.model', model);
	for (const [name, content] of Object.entries(parts)) zip.file(name, content);
	return file('part.3mf', await zip.generateAsync({ type: 'uint8array' }));
}

/** One triangle in the xy plane, 10 units along each axis. */
export const TRIANGLE_MESH = (attributes = '') =>
	'<mesh><vertices><vertex x="0" y="0" z="0"/><vertex x="10" y="0" z="0"/><vertex x="0" y="10" z="0"/></vertices>' +
	`<triangles><triangle v1="0" v2="1" v3="2" ${attributes}/></triangles></mesh>`;
