import { growingFloat32 } from './grow';
import {
	damaged,
	MODEL_IMPORT_LIMITS,
	srgbToLinear,
	tooLarge,
	type LinearColor,
	type SourceMaterial,
	type SourceTexture,
} from './source-model';
import { finiteNumber } from './text-lines';
import type { OpenElement } from './walk-xml';

export const CORE_NS = 'http://schemas.microsoft.com/3dmanufacturing/core/2015/02';
export const MATERIAL_NS = 'http://schemas.microsoft.com/3dmanufacturing/material/2015/02';
export const PRODUCTION_NS = 'http://schemas.microsoft.com/3dmanufacturing/production/2015/06';

/** A numbered list a triangle picks from: whole materials, colours, or places in a texture. */
export interface PropertyGroup {
	readonly kind: 'material' | 'color' | 'uv';
	/** The first entry in the shared table of its kind. */
	readonly first: number;
	count: number;
	/** The textured material of a `uv` group. */
	readonly material: number;
}

export interface TextureReference extends Pick<SourceTexture, 'wrapU' | 'wrapV'> {
	readonly path: string;
}

/** The colours, texture places and materials of every model part of one package. */
export class ThreeMfResources {
	readonly colors = growingFloat32(MODEL_IMPORT_LIMITS.vertices * 4, 'colours');
	readonly uvs = growingFloat32(MODEL_IMPORT_LIMITS.vertices * 2, 'texture coordinates');
	readonly materials: SourceMaterial[] = [];
	/** Read from the package once every part is parsed. */
	readonly textures: TextureReference[] = [];

	#declarations = 0;

	/** Counts something kept for the whole import that costs a few bytes to declare. */
	declare(): void {
		if (++this.#declarations > MODEL_IMPORT_LIMITS.declarations)
			tooLarge('The 3MF declares too many objects.');
	}

	addMaterial(material: SourceMaterial): number {
		if (this.materials.length >= MODEL_IMPORT_LIMITS.materials)
			tooLarge('The model has too many materials.');
		return this.materials.push(material) - 1;
	}
}

/** The resources one model part declares, by the numbers it gives them. */
export class PartProperties {
	readonly #groups = new Map<string, PropertyGroup>();
	readonly #textures = new Map<string, number>();
	#open: PropertyGroup | undefined;

	constructor(private readonly shared: ThreeMfResources) {}

	group(id: string): PropertyGroup | undefined {
		return this.#groups.get(id);
	}

	/** Takes an element of `resources` that is a property; false for any other. */
	open(element: OpenElement): boolean {
		if (element.namespace === CORE_NS) {
			if (element.local === 'basematerials')
				this.#start(element, 'material', this.shared.materials.length);
			else if (element.local === 'base') this.#base(element);
			else return false;
			return true;
		}
		if (element.namespace !== MATERIAL_NS) return false;
		switch (element.local) {
			case 'colorgroup':
				this.#start(element, 'color', this.shared.colors.length / 4);
				return true;
			case 'color':
				if (this.#open?.kind === 'color') {
					for (const channel of displayColor(element.attribute('color')))
						this.shared.colors.push(channel);
					this.#open.count++;
				}
				return true;
			case 'texture2d':
				this.#texture(element);
				return true;
			case 'texture2dgroup': {
				const texture = this.#textures.get(element.attribute('texid') ?? '');
				if (texture === undefined) return false;
				const material = this.shared.addMaterial({ color: [1, 1, 1, 1], texture });
				this.#start(element, 'uv', this.shared.uvs.length / 2, material);
				return true;
			}
			case 'tex2coord':
				if (this.#open?.kind === 'uv') {
					this.shared.uvs.push(finiteNumber(element.attribute('u')));
					this.shared.uvs.push(finiteNumber(element.attribute('v')));
					this.#open.count++;
				}
				return true;
			default:
				return false;
		}
	}

	#start(element: OpenElement, kind: PropertyGroup['kind'], first: number, material = -1): void {
		const id = element.attribute('id') ?? damaged('A 3MF resource has no id.');
		this.shared.declare();
		this.#open = { kind, first, count: 0, material };
		this.#groups.set(id, this.#open);
	}

	#base(element: OpenElement): void {
		if (this.#open?.kind !== 'material') return;
		const name = element.attribute('name')?.slice(0, 255);
		const color = displayColor(element.attribute('displaycolor'));
		this.shared.addMaterial({ color, ...(name ? { name } : {}) });
		this.#open.count++;
	}

	#texture(element: OpenElement): void {
		const id = element.attribute('id');
		const path = element.attribute('path');
		if (!id || !path) return damaged('A 3MF texture has no path.');
		if (this.shared.textures.length >= MODEL_IMPORT_LIMITS.textures)
			tooLarge('The model has too many textures.');
		this.#textures.set(id, this.shared.textures.length);
		this.shared.textures.push({
			path,
			wrapU: wrapMode(element.attribute('tilestyleu')),
			wrapV: wrapMode(element.attribute('tilestylev')),
		});
	}
}

function wrapMode(style: string | undefined): SourceTexture['wrapU'] {
	if (style === 'mirror') return 33648;
	return style === 'clamp' || style === 'none' ? 33071 : 10497;
}

/** `#RRGGBB` or `#RRGGBBAA`, in sRGB. */
function displayColor(value: string | undefined): LinearColor {
	if (!value || !/^#(?:[\da-f]{6}|[\da-f]{8})$/i.test(value))
		return damaged('A 3MF colour is not valid.');
	const channel = (at: number) => Number.parseInt(value.slice(at, at + 2), 16) / 255;
	return [
		srgbToLinear(channel(1)),
		srgbToLinear(channel(3)),
		srgbToLinear(channel(5)),
		value.length > 7 ? channel(7) : 1,
	];
}
