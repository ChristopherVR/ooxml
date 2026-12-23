import {
	MODEL_IMPORT_LIMITS,
	srgbToLinear,
	tooLarge,
	type ImportLosses,
	type ModelFile,
	type SourceMaterial,
	type SourceTexture,
} from './source-model';
import { finiteNumber, lineWords, textLines } from './text-lines';
import { baseName, pickedFile, readTexture } from './textures';

type Rgb = [number, number, number];

interface Draft {
	name: string;
	diffuse?: Rgb | undefined;
	emissive?: Rgb | undefined;
	alpha: number;
	shininess?: number;
	metallic?: number;
	roughness?: number;
	map?: TextureMap;
}

interface TextureMap {
	path: string;
	clamp: boolean;
	uv: [scaleU: number, scaleV: number, offsetU: number, offsetV: number];
}

/** How many words follow each option of a texture map (`-o`, `-s` and `-t` take one to three). */
const MAP_OPTIONS: ReadonlyMap<string, number> = new Map([
	['-blendu', 1],
	['-blendv', 1],
	['-boost', 1],
	['-bm', 1],
	['-cc', 1],
	['-clamp', 1],
	['-colorspace', 1],
	['-imfchan', 1],
	['-mm', 2],
	['-o', 3],
	['-s', 3],
	['-t', 3],
	['-texres', 1],
	['-type', 1],
]);
const VARIABLE_OPTIONS = new Set(['-o', '-s', '-t']);

/** Materials and the pictures they name, from the libraries the user picked with an OBJ. */
export class MaterialLibrary {
	readonly materials: SourceMaterial[] = [];
	readonly textures: SourceTexture[] = [];
	readonly #byName = new Map<string, number>();
	readonly #textureKeys = new Map<string, number | undefined>();

	constructor(
		private readonly files: readonly ModelFile[],
		private readonly losses: ImportLosses,
	) {}

	indexOf(name: string): number {
		return this.#byName.get(name) ?? -1;
	}

	read(bytes: Uint8Array): void {
		let draft: Draft | undefined;
		for (const line of textLines(new TextDecoder().decode(bytes))) {
			const words = lineWords(line);
			const keyword = words[0]?.toLowerCase();
			if (!keyword || keyword.startsWith('#')) continue;
			if (keyword === 'newmtl') {
				this.#finish(draft);
				draft = { name: restOfLine(line), alpha: 1 };
			} else if (draft) this.#property(draft, keyword, words, line);
		}
		this.#finish(draft);
	}

	#property(draft: Draft, keyword: string, words: readonly string[], line: string): void {
		switch (keyword) {
			case 'kd':
				draft.diffuse = this.#color(words) ?? draft.diffuse;
				break;
			case 'ke':
				draft.emissive = this.#color(words) ?? draft.emissive;
				break;
			case 'd':
				draft.alpha = unit(finiteNumber(words[words[1] === '-halo' ? 2 : 1]));
				break;
			case 'tr':
				draft.alpha = 1 - unit(finiteNumber(words[1]));
				break;
			case 'ns':
				draft.shininess = Math.max(0, finiteNumber(words[1]));
				break;
			case 'pm':
				draft.metallic = unit(finiteNumber(words[1]));
				break;
			case 'pr':
				draft.roughness = unit(finiteNumber(words[1]));
				break;
			case 'map_kd':
				draft.map = readMap(words, line);
				break;
			case 'map_ka':
				// The ambient map repeats the diffuse one in practice, and glTF has no ambient term.
				break;
			default:
				if (/^(?:map_|bump|disp|decal|refl|norm)/.test(keyword)) this.losses.materials = true;
		}
	}

	#color(words: readonly string[]): Rgb | undefined {
		if (words[1] === 'spectral' || words[1] === 'xyz') {
			this.losses.materials = true;
			return undefined;
		}
		const red = finiteNumber(words[1]);
		const green = words[2] === undefined ? red : finiteNumber(words[2]);
		const blue = words[3] === undefined ? red : finiteNumber(words[3]);
		return [srgbToLinear(red), srgbToLinear(green), srgbToLinear(blue)];
	}

	#finish(draft: Draft | undefined): void {
		if (!draft || this.#byName.has(draft.name)) return;
		if (this.materials.length >= MODEL_IMPORT_LIMITS.materials)
			tooLarge('The model has too many materials.');
		const { name, diffuse, emissive, alpha, shininess, metallic, map } = draft;
		const texture = map && this.#texture(map);
		// Without a colour of its own, a textured part shows its picture as it is.
		const [red, green, blue] = diffuse ?? (texture === undefined ? [0.6, 0.6, 0.6] : [1, 1, 1]);
		// The Blinn-Phong exponent as the width of a microfacet lobe.
		const roughness =
			draft.roughness ?? (shininess === undefined ? undefined : Math.sqrt(2 / (shininess + 2)));
		this.#byName.set(name, this.materials.length);
		this.materials.push({
			name: name.slice(0, 255),
			color: [red, green, blue, alpha],
			...(emissive ? { emissive } : {}),
			...(metallic === undefined ? {} : { metallic }),
			...(roughness === undefined ? {} : { roughness }),
			...(texture === undefined ? {} : { texture, uvTransform: map!.uv }),
		});
	}

	#texture(map: TextureMap): number | undefined {
		const key = `${baseName(map.path)}\n${map.clamp}`;
		if (this.#textureKeys.has(key)) return this.#textureKeys.get(key);
		const wrap = map.clamp ? 33071 : 10497;
		const texture = readTexture(pickedFile(this.files, map.path)?.bytes, this.losses, {
			wrapU: wrap,
			wrapV: wrap,
		});
		const index = texture && this.textures.push(texture) - 1;
		this.#textureKeys.set(key, index);
		return index;
	}
}

/** The options of a texture map, then its file name, which may hold spaces. */
function readMap(words: readonly string[], line: string): TextureMap {
	const uv: TextureMap['uv'] = [1, 1, 0, 0];
	let clamp = false;
	let at = 1;
	while (at < words.length - 1) {
		const option = words[at]!.toLowerCase();
		const most = MAP_OPTIONS.get(option);
		if (most === undefined) break;
		const args: string[] = [];
		at++;
		while (args.length < most && at < words.length - 1) {
			if (VARIABLE_OPTIONS.has(option) && args.length && Number.isNaN(Number(words[at]))) break;
			args.push(words[at++]!);
		}
		if (option === '-clamp') clamp = args[0]?.toLowerCase() === 'on';
		if (option === '-s') {
			uv[0] = finiteNumber(args[0]);
			uv[1] = args[1] === undefined ? 1 : finiteNumber(args[1]);
		}
		if (option === '-o') {
			uv[2] = finiteNumber(args[0]);
			uv[3] = args[1] === undefined ? 0 : finiteNumber(args[1]);
		}
	}
	return { path: at === 1 ? restOfLine(line) : words.slice(at).join(' '), clamp, uv };
}

/** What follows the first word, inner spaces kept. */
export function restOfLine(line: string): string {
	const start = line.trimStart();
	let end = 0;
	while (end < start.length && start.charCodeAt(end) > 32) end++;
	return start.slice(end).trim();
}

const unit = (value: number): number => Math.min(1, Math.max(0, value));
