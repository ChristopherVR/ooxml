// The parts of a package that a merge does not look into (pictures, embedded files, charts, the
// theme, add-in data), known by what they hold: bytes, content type and, in turn, the parts they
// refer to. Two versions that store one picture under other names have the same, two pictures under
// one name are two parts, and a part always comes with everything it needs.
import { contentHash } from './content-hash';
import {
	type DeclaredType,
	decoder,
	declaredType,
	dirName,
	encoder,
	parseRelationships,
	relsPathOf,
	resolveTarget,
} from './package';
import { unescapeAttr } from './scan';

/** Where a relationship leads: a part by its key, or an address taken as it is. */
export interface Target {
	type: string;
	part?: string;
	to?: string;
	external?: boolean;
}
export interface StoredPart {
	data: Uint8Array;
	type: DeclaredType | undefined;
	rels: ({ id: string } & Target)[];
}
/** The relationships of a part, and the ids of those that its text names. */
export interface Links {
	rels: readonly ({ id: string } & Target)[];
	used: Set<string>;
}
export const NO_LINKS: Links = { rels: [], used: new Set() };
/** Every part of the three versions, by key. */
export type PartStore = Map<string, StoredPart>;

/** The number at the end of a name; '' for one too long to count on from. */
export const trailingNumber = (name: string): string => /(?<!\d)\d{1,9}$/.exec(name)?.[0] ?? '';

const MARK = '@rel:';
const TOKEN = /@rel:([^"'<>\s]+)/g;
/** A relationship as text that can stand in an attribute. */
export const relToken = ({ type, part, to, external }: Target): string =>
	MARK +
	encodeURIComponent(JSON.stringify([type, part ?? '', to ?? '', external ? 1 : 0])).replace(
		/'/g,
		'%27',
	);
export function readToken(token: string): Target {
	const [type, part, to, external] = JSON.parse(decodeURIComponent(token.slice(MARK.length))) as [
		string,
		string,
		string,
		number,
	];
	return { type, ...(part ? { part } : { to }), ...(external ? { external: true } : {}) };
}
/** Replaces each relationship in `xml` by the id that `idOf` gives for it. */
export const replaceTokens = (xml: string, idOf: (target: Target) => string): string =>
	xml.includes(MARK) ? xml.replace(TOKEN, (token) => idOf(readToken(token))) : xml;
export const targetsIn = (xml: string): Target[] =>
	xml.includes(MARK) ? [...xml.matchAll(TOKEN)].map(([token]) => readToken(token)) : [];

/** Reads the parts of one package into the store. */
export class PartReader {
	/** Key of each part that was reached, by its path. */
	readonly keys = new Map<string, string>();
	readonly #open = new Set<string>();

	constructor(
		private readonly files: ReadonlyMap<string, Uint8Array>,
		private readonly types: string,
		readonly typeOf: (path: string) => DeclaredType | undefined,
		private readonly store: PartStore,
	) {}

	text(path: string): string | undefined {
		const data = this.files.get(path);
		return data && decoder.decode(data);
	}
	/** The relationships of the part `path`, or of the package for ''. */
	targets(path: string, xml = this.text(relsPathOf(path))): ({ id: string } & Target)[] {
		return parseRelationships(xml).map(({ id, type, target, external }) => {
			const to = unescapeAttr(target);
			if (external) return { id, type, to, external };
			const name = resolveTarget(dirName(path), to.split('#')[0]!);
			const found = [name, safeDecode(name)].find((item) => this.files.has(item));
			return found === undefined
				? { id, type, to: `/${name}` }
				: { id, type, part: this.key(found) };
		});
	}
	key(path: string): string {
		const known = this.keys.get(path);
		if (known !== undefined) return known;
		const data = this.files.get(path)!;
		// Where parts refer to each other in a circle, the first is known by its bytes alone.
		const inner = `bytes:${contentHash(data)}`;
		if (this.#open.has(path)) return inner;
		this.#open.add(path);
		const type = this.typeOf(path) ?? declaredType(this.types, path);
		const rels = this.targets(path);
		this.#open.delete(path);
		const key = contentHash(
			encoder.encode(
				JSON.stringify([
					contentHash(data),
					type?.type ?? '',
					rels.map((rel) => [rel.id, rel.type, rel.part ?? '', rel.to ?? '']),
				]),
			),
		);
		this.keys.set(path, key);
		for (const name of [key, inner])
			if (!this.store.has(name)) this.store.set(name, { data, type, rels });
		return key;
	}
	/** `xml` of a part with its relationship ids replaced by what they lead to. */
	inline(xml: string, { rels, used }: Links): string {
		if (!rels.length) return xml;
		return xml.replace(/(\s\w+:\w+\s*=\s*)(?:"([^"]*)"|'([^']*)')/g, (all, head: string, a, b) => {
			const id = (a ?? b) as string;
			const rel = rels.find((item) => item.id === id);
			if (!rel || /^\s(?:xmlns|xml):/.test(head)) return all as string;
			used.add(id);
			return `${head}"${relToken(rel)}"`;
		});
	}
}

function safeDecode(name: string): string {
	try {
		return decodeURIComponent(name);
	} catch {
		return name;
	}
}
