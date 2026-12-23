import { growingFloat32, growingInt32, growingUint32 } from './grow';
import { readPlyHeader, type PlyElement, type PlyProperty, type PlyScalar } from './ply-header';
import { plyValues, type PlyValues } from './ply-values';
import {
	damaged,
	MODEL_IMPORT_LIMITS,
	srgbToLinear,
	tooLarge,
	type ImportLosses,
	type SourceMesh,
	type SourceModel,
} from './source-model';
import { polygonBudget, triangulate } from './triangulate';

const COLOR_NAMES: readonly (readonly string[])[] = [
	['red', 'r', 'diffuse_red'],
	['green', 'g', 'diffuse_green'],
	['blue', 'b', 'diffuse_blue'],
	['alpha', 'a', 'diffuse_alpha'],
];

/**
 * Reads the polygon file format: `vertex` positions, normals and colours, `face` polygons with
 * their colours, and `tristrips`. It names neither a unit nor an up axis, so both are kept as they
 * are, one unit to the metre. Integer colours are sRGB, as the programs that write them take them.
 */
export function readPly(bytes: Uint8Array, losses: ImportLosses): SourceModel {
	const header = readPlyHeader(bytes);
	const values = plyValues(bytes, header);
	let vertices: PlyVertices | undefined;
	let faces: PlyFaces | undefined;
	for (const element of header.elements) {
		if (!element.properties.length) continue;
		// Every value takes a byte at least, so a count cannot promise more work than there is file.
		values.expect(element.count * element.properties.length);
		if (element.name === 'vertex' && !vertices) vertices = readVertices(element, values);
		else if ((element.name === 'face' || element.name === 'tristrips') && vertices && !faces)
			faces = readFaces(element, values, vertices, losses);
		else {
			skipElement(element, values);
			if (element.count) losses[element.name === 'material' ? 'materials' : 'geometry'] = true;
		}
	}
	if (!vertices) return damaged('The PLY file has no vertices.');
	if (header.namesTexture) losses.materials = true;
	const mesh: SourceMesh = {
		positions: vertices.positions,
		corners: faces?.corners ?? new Uint32Array(),
		...(vertices.normals && faces
			? { normals: vertices.normals, cornerNormals: new Int32Array(faces.corners) }
			: {}),
		...(faces?.colors
			? faces.colors
			: vertices.colors && faces
				? { colors: vertices.colors, cornerColors: new Int32Array(faces.corners) }
				: {}),
	};
	return { placements: [{ mesh }], materials: [], textures: [], metresPerUnit: 1, up: 'y' };
}

const missingVertex = () => damaged('A face names a vertex that is not there.');

interface PlyVertices {
	positions: Float64Array;
	normals?: Float32Array;
	colors?: Float32Array;
}

interface PlyFaces {
	corners: Uint32Array;
	colors?: { colors: Float32Array; cornerColors: Int32Array };
}

function readVertices(element: PlyElement, values: PlyValues): PlyVertices {
	const { count, properties } = element;
	if (count > MODEL_IMPORT_LIMITS.vertices) tooLarge('The model has too many vertices.');
	const find = (names: readonly string[]) =>
		properties.findIndex((p) => !p.length && names.includes(p.name));
	const position = ['x', 'y', 'z'].map((name) => find([name]));
	if (position.includes(-1)) damaged('The PLY vertices have no position.');
	const normal = ['nx', 'ny', 'nz'].map((name) => find([name]));
	const color = colorColumns(properties);
	const positions = new Float64Array(count * 3);
	const normals = normal.includes(-1) ? undefined : new Float32Array(count * 3);
	const colors = color ? new Float32Array(count * 4) : undefined;
	const row = new Float64Array(properties.length);
	for (let vertex = 0; vertex < count; vertex++) {
		properties.forEach((property, i) => {
			row[i] = property.length ? skipList(property, values) : values.next(property.type);
		});
		for (let axis = 0; axis < 3; axis++) {
			positions[vertex * 3 + axis] = row[position[axis]!]!;
			if (normals) normals[vertex * 3 + axis] = row[normal[axis]!]!;
		}
		if (color && colors) colors.set(linearColor(row, color, properties), vertex * 4);
	}
	return { positions, ...(normals ? { normals } : {}), ...(colors ? { colors } : {}) };
}

function readFaces(
	element: PlyElement,
	values: PlyValues,
	vertices: PlyVertices,
	losses: ImportLosses,
): PlyFaces {
	const { count, properties, name } = element;
	const indexColumn = properties.findIndex(
		(p) => p.length && (p.name === 'vertex_indices' || p.name === 'vertex_index'),
	);
	const color = colorColumns(properties);
	const corners = growingUint32(MODEL_IMPORT_LIMITS.triangles * 3, 'triangles');
	const cornerColors = growingInt32(MODEL_IMPORT_LIMITS.triangles * 3, 'triangles');
	const colors = growingFloat32(MODEL_IMPORT_LIMITS.vertices * 4, 'colours');
	const budget = polygonBudget();
	const vertexCount = vertices.positions.length / 3;
	const row = new Float64Array(properties.length);
	for (let face = 0; face < count; face++) {
		let polygon: number[] = [];
		properties.forEach((property, i) => {
			if (i === indexColumn) polygon = readList(property, values);
			else row[i] = property.length ? skipList(property, values) : values.next(property.type);
		});
		if (color) for (const channel of linearColor(row, color, properties)) colors.push(channel);
		const emit = (a: number, b: number, c: number) => {
			for (const corner of [a, b, c]) {
				const index = polygon[corner]!;
				if (!Number.isInteger(index) || index < 0 || index >= vertexCount) missingVertex();
				corners.push(index);
				if (color) cornerColors.push(face);
			}
		};
		if (name === 'tristrips') cutStrips(polygon, emit);
		else if (polygon.length < 3) losses.geometry ||= polygon.length > 0;
		else {
			// The cut looks at every corner's place first, so an index is checked before it.
			for (const index of polygon) if (!(index >= 0 && index < vertexCount)) missingVertex();
			if (!triangulate(polygon, vertices.positions, budget, emit)) losses.geometry = true;
		}
	}
	return {
		corners: corners.view(),
		...(color ? { colors: { colors: colors.view(), cornerColors: cornerColors.view() } } : {}),
	};
}

/** Triangle strips, one after another with -1 between them; every second triangle turns round. */
function cutStrips(
	strip: readonly number[],
	emit: (a: number, b: number, c: number) => void,
): void {
	let start = 0;
	for (let i = 0; i < strip.length; i++) {
		if (strip[i] === -1) start = i + 1;
		else if (i - start >= 2) {
			if ((i - start) % 2) emit(i - 1, i - 2, i);
			else emit(i - 2, i - 1, i);
		}
	}
}

function readList(property: PlyProperty, values: PlyValues): number[] {
	const length = values.next(property.length!);
	if (!Number.isInteger(length) || length < 0) return damaged('A PLY list has no valid length.');
	if (length > MODEL_IMPORT_LIMITS.vertices) tooLarge('A PLY list is too long.');
	values.expect(length);
	const list: number[] = [];
	for (let i = 0; i < length; i++) list.push(values.next(property.type));
	return list;
}

function skipList(property: PlyProperty, values: PlyValues): number {
	readList(property, values);
	return 0;
}

function skipElement({ count, properties }: PlyElement, values: PlyValues): void {
	for (let row = 0; row < count; row++)
		for (const property of properties) {
			if (property.length) skipList(property, values);
			else values.next(property.type);
		}
}

/** The columns of red, green, blue and alpha (-1 when it has none); undefined without a colour. */
function colorColumns(properties: readonly PlyProperty[]): readonly number[] | undefined {
	const columns = COLOR_NAMES.map((names) =>
		properties.findIndex((p) => !p.length && names.includes(p.name)),
	);
	return columns.slice(0, 3).includes(-1) ? undefined : columns;
}

function linearColor(
	row: Float64Array,
	columns: readonly number[],
	properties: readonly PlyProperty[],
): number[] {
	return columns.map((column, i) => {
		if (column < 0) return 1;
		const value = row[column]! / fullScale(properties[column]!.type);
		return i === 3 ? Math.min(1, Math.max(0, value)) : srgbToLinear(value);
	});
}

const fullScale = (type: PlyScalar): number =>
	type.startsWith('f') ? 1 : type === 'i2' || type === 'u2' ? 65535 : 255;
