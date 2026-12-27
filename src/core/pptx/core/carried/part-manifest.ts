/**
 * What the relationship ids of a slide lead to, as the person who shared the slide tells the others.
 *
 * The elements of a shared deck name their charts, diagrams, objects and pictures by the ids of the
 * file they were read from. This says of each id what kind of part it is and gives a digest of the
 * part with everything below it, so that somebody who has the same content in their own file knows
 * it, and somebody who has not can ask for it by that digest. It also has the names of these parts,
 * by which the model of an element refers to them.
 *
 * The text can come from another person's client: nothing in it is trusted, and no part is ever
 * written under a name that is in it.
 *
 * @module core/carried/part-manifest
 */
import { isCarriedValue, MAX_HEADER_LENGTH, MAX_PARTS, MAX_RELATIONSHIPS } from './format';

export interface ManifestPart {
	/** Relationship type. */
	readonly type: string;
	readonly digest: string;
	/** The part and those below it, in the order `source-parts.ts` finds them. */
	readonly names: readonly string[];
	/** Digest of the data of an unedited chart, see `chartDigest`. */
	readonly chart?: string | undefined;
}

export interface PartManifest {
	/** Fingerprint of the file, as the slide has it. */
	readonly file?: string | undefined;
	readonly parts: ReadonlyMap<string, ManifestPart>;
	/** Addresses outside the file. */
	readonly links: ReadonlyMap<string, { readonly type: string; readonly target: string }>;
	/** Ids that lead to a slide; the model says to which. */
	readonly slides: ReadonlySet<string>;
}

const DIGEST = /^[0-9a-f]{32}$/u;
export const isPartDigest = (value: unknown): value is string =>
	typeof value === 'string' && DIGEST.test(value);

export function writeManifest(manifest: PartManifest): string {
	const types: string[] = [];
	const typeIndex = (type: string): number => {
		const known = types.indexOf(type);
		return known === -1 ? types.push(type) - 1 : known;
	};
	const p = [...manifest.parts].map(([id, { type, digest, names, chart }]) => [
		id,
		typeIndex(type),
		digest,
		names,
		...(chart === undefined ? [] : [chart]),
	]);
	const l = [...manifest.links].map(([id, { type, target }]) => [id, typeIndex(type), target]);
	return JSON.stringify({
		v: 1,
		...(manifest.file !== undefined && { f: manifest.file }),
		t: types,
		p,
		l,
		s: [...manifest.slides],
	});
}

const isList = (value: unknown, max: number): value is unknown[] =>
	Array.isArray(value) && value.length <= max;

/** The manifest in `text`, or `undefined` when anything in it is not valid. */
export function readManifest(text: unknown): PartManifest | undefined {
	if (typeof text !== 'string' || text.length > MAX_HEADER_LENGTH) return undefined;
	let value: unknown;
	try {
		value = JSON.parse(text);
	} catch {
		return undefined;
	}
	if (typeof value !== 'object' || value === null) return undefined;
	const { v, f, t, p, l, s } = value as Record<string, unknown>;
	if (
		v !== 1 ||
		!(f === undefined || isCarriedValue(f)) ||
		!isList(t, MAX_RELATIONSHIPS) ||
		!t.every(isCarriedValue) ||
		!isList(p, MAX_RELATIONSHIPS) ||
		!isList(l, MAX_RELATIONSHIPS) ||
		!isList(s, MAX_RELATIONSHIPS) ||
		!s.every(isCarriedValue)
	)
		return undefined;
	const parts = new Map<string, ManifestPart>();
	for (const entry of p) {
		if (!isList(entry, 5)) return undefined;
		const [id, type, digest, names, chart] = entry;
		const known = t[type as number];
		if (
			!isCarriedValue(id) ||
			!isCarriedValue(known) ||
			!isPartDigest(digest) ||
			!isList(names, MAX_PARTS) ||
			names.length === 0 ||
			!names.every(isCarriedValue) ||
			!(chart === undefined || isCarriedValue(chart))
		)
			return undefined;
		parts.set(id, { type: known, digest, names, ...(chart !== undefined && { chart }) });
	}
	const links = new Map<string, { type: string; target: string }>();
	for (const entry of l) {
		if (!isList(entry, 3)) return undefined;
		const [id, type, target] = entry;
		const known = t[type as number];
		if (!isCarriedValue(id) || !isCarriedValue(known) || !isCarriedValue(target)) return undefined;
		links.set(id, { type: known, target });
	}
	return { ...(f !== undefined && { file: f }), parts, links, slides: new Set(s) };
}
