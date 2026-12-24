import { growingFloat64, growingInt32, growingUint32 } from './grow';
import {
	damaged,
	MODEL_IMPORT_LIMITS,
	ModelImportError,
	type ImportLosses,
	type SourceMesh,
	type SourceTransform,
} from './source-model';
import { finiteNumber, lineWords, wholeNumber } from './text-lines';
import {
	CORE_NS,
	MATERIAL_NS,
	PartProperties,
	PRODUCTION_NS,
	type PropertyGroup,
	type ThreeMfResources,
} from './threemf-resources';
import { walkXml, type OpenElement } from './walk-xml';

/** Names sets of triangles for editing; nothing is drawn differently without it. */
const TRIANGLE_SETS_NS = 'http://schemas.microsoft.com/3dmanufacturing/trianglesets/2021/07';
const UNDERSTOOD = new Set([CORE_NS, MATERIAL_NS, PRODUCTION_NS, TRIANGLE_SETS_NS]);

const METRES: ReadonlyMap<string, number> = new Map([
	['micron', 1e-6],
	['millimeter', 1e-3],
	['centimeter', 1e-2],
	['inch', 0.0254],
	['foot', 0.3048],
	['meter', 1],
]);

/** An object placed by a build item or a component. */
export interface ObjectReference {
	readonly objectId: string;
	/** Another model part of the same package (production extension). */
	readonly path?: string;
	readonly transform?: SourceTransform;
}

export interface ThreeMfObject {
	readonly type: string;
	readonly components: ObjectReference[];
	mesh?: SourceMesh;
}

export interface ThreeMfPart {
	readonly metresPerUnit: number;
	readonly objects: ReadonlyMap<string, ThreeMfObject>;
	readonly items: readonly ObjectReference[];
}

/** Reads one `.model` part: its resources, objects and build items (3MF core, chapters 3 to 5). */
export function readThreeMfPart(
	xml: string,
	resources: ThreeMfResources,
	losses: ImportLosses,
): ThreeMfPart {
	const objects = new Map<string, ThreeMfObject>();
	const items: ObjectReference[] = [];
	const properties = new PartProperties(resources);
	let metresPerUnit = 0;
	let object: ThreeMfObject | undefined;
	let mesh: MeshReader | undefined;

	walkXml(
		xml,
		(element, parent) => {
			const { namespace, local } = element;
			if (!parent) {
				if (namespace !== CORE_NS || local !== 'model') damaged('The part is not a 3MF model.');
				checkExtensions(element);
				metresPerUnit =
					METRES.get(element.attribute('unit') ?? 'millimeter') ??
					damaged('The 3MF unit is not known.');
			} else if (namespace === CORE_NS && local === 'vertex') mesh?.vertex(element);
			else if (namespace === CORE_NS && local === 'triangle') mesh?.triangle(element);
			else if (properties.open(element)) return;
			else if (namespace !== CORE_NS) {
				if (namespace === MATERIAL_NS) losses.materials = true;
				else if ((mesh || parent.local === 'resources') && !UNDERSTOOD.has(namespace))
					losses.geometry = true;
			} else if (local === 'object') {
				resources.declare();
				const id = element.attribute('id') ?? damaged('A 3MF object has no id.');
				object = { type: element.attribute('type') ?? 'model', components: [] };
				objects.set(id, object);
				mesh = new MeshReader(element, properties, resources, losses);
			} else if (local === 'component' || local === 'item') {
				resources.declare();
				(local === 'item' ? items : object?.components)?.push(reference(element));
			}
		},
		(element) => {
			if (element.namespace !== CORE_NS) return;
			if (element.local === 'mesh' && object && mesh) object.mesh = mesh.finish();
			if (element.local === 'object') object = mesh = undefined;
		},
	);
	return { metresPerUnit, objects, items };
}

/** A file says which extensions a reader has to know to show it as it is meant. */
function checkExtensions(model: OpenElement): void {
	for (const prefix of lineWords(model.attribute('requiredextensions') ?? ''))
		if (!UNDERSTOOD.has(model.namespaceOf(prefix) ?? ''))
			throw new ModelImportError(
				'unsupported',
				'The 3MF needs an extension that is not supported.',
			);
}

function reference(element: OpenElement): ObjectReference {
	const path = element.attribute('path', PRODUCTION_NS);
	const matrix = element.attribute('transform');
	const transform = matrix === undefined ? undefined : lineWords(matrix).map(finiteNumber);
	if (transform && transform.length !== 12) damaged('A 3MF transform does not have 12 numbers.');
	return {
		objectId: element.attribute('objectid') ?? damaged('A 3MF component names no object.'),
		...(path ? { path } : {}),
		...(transform ? { transform } : {}),
	};
}

class MeshReader {
	readonly #positions = growingFloat64(MODEL_IMPORT_LIMITS.vertices * 3, 'vertices');
	readonly #corners = growingUint32(MODEL_IMPORT_LIMITS.triangles * 3, 'triangles');
	readonly #materials = growingInt32(MODEL_IMPORT_LIMITS.triangles, 'triangles');
	readonly #colors = growingInt32(MODEL_IMPORT_LIMITS.triangles * 3, 'triangles');
	readonly #uvs = growingInt32(MODEL_IMPORT_LIMITS.triangles * 3, 'triangles');
	readonly #group: string | undefined;
	readonly #index: string | undefined;

	constructor(
		object: OpenElement,
		private readonly properties: PartProperties,
		private readonly resources: ThreeMfResources,
		private readonly losses: ImportLosses,
	) {
		this.#group = object.attribute('pid');
		this.#index = object.attribute('pindex');
	}

	vertex(element: OpenElement): void {
		for (const axis of ['x', 'y', 'z']) this.#positions.push(finiteNumber(element.attribute(axis)));
	}

	triangle(element: OpenElement): void {
		const count = this.#positions.length / 3;
		for (const name of ['v1', 'v2', 'v3']) {
			const index = wholeNumber(element.attribute(name));
			if (index < 0 || index >= count) damaged('A triangle names a vertex that is not there.');
			this.#corners.push(index);
		}
		// A triangle without a property of its own takes the object's for all three corners.
		const first = element.attribute('p1');
		const id = first === undefined ? this.#group : (element.attribute('pid') ?? this.#group);
		const group = id === undefined ? undefined : this.properties.group(id);
		if (id !== undefined && !group) this.losses.materials = true;
		const start = first ?? this.#index ?? '0';
		const picks = [start, element.attribute('p2') ?? start, element.attribute('p3') ?? start].map(
			(word) => this.#pick(group, first === undefined ? start : word),
		);
		const known = group && !picks.includes(-1) ? group : undefined;
		this.#materials.push(
			known?.kind === 'material' ? picks[0]! : known?.kind === 'uv' ? known.material : -1,
		);
		for (const pick of picks) {
			this.#colors.push(known?.kind === 'color' ? pick : -1);
			this.#uvs.push(known?.kind === 'uv' ? pick : -1);
		}
	}

	#pick(group: PropertyGroup | undefined, word: string): number {
		if (!group) return -1;
		const index = wholeNumber(word);
		if (index >= 0 && index < group.count) return group.first + index;
		this.losses.materials = true;
		return -1;
	}

	finish(): SourceMesh {
		return {
			positions: this.#positions.view(),
			corners: this.#corners.view(),
			materials: this.#materials.view(),
			cornerColors: this.#colors.view(),
			cornerUvs: this.#uvs.view(),
			colors: this.resources.colors.view(),
			uvs: this.resources.uvs.view(),
		};
	}
}
