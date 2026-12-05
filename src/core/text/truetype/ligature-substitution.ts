/**
 * Direct OpenType GSUB ligature substitutions (lookup type 4, including extension lookups)
 * for the default Latin language system. A cluster keeps its original Unicode text.
 */
import { coverage, readU16 as u16, readU32 as u32 } from './layout-table';
import type { TrueTypeFont } from './parse';

export interface GlyphCluster {
	glyph: number;
	text: string;
}

interface LigatureLookups {
	view: DataView;
	lookups: number[][];
}

const tagAt = (v: DataView, at: number) =>
	at + 4 <= v.byteLength
		? String.fromCharCode(...new Uint8Array(v.buffer, v.byteOffset + at, 4))
		: '';

const offset16 = (v: DataView, base: number, field: number) => {
	const offset = u16(v, field);
	return offset && base + offset < v.byteLength ? base + offset : 0;
};

/** Ligature-feature lookup indices for Latin, or the default script when Latin is absent. */
function featureLookups(view: DataView, tags: readonly string[]): number[] {
	const scripts = offset16(view, 0, 4);
	const features = offset16(view, 0, 6);
	if (!scripts || !features) return [];
	let latin = 0;
	let fallback = 0;
	for (let i = 0, count = u16(view, scripts); i < count; i++) {
		const record = scripts + 2 + i * 6;
		const tag = tagAt(view, record);
		if (!tag) break;
		if (tag === 'latn') latin = offset16(view, scripts, record + 4);
		if (tag === 'DFLT') fallback = offset16(view, scripts, record + 4);
	}
	const script = latin || fallback;
	const lang = script && offset16(view, script, script);
	if (!lang) return [];
	const featureCount = u16(view, features);
	const indices = new Set<number>();
	for (let i = 0, count = u16(view, lang + 4); i < count; i++) {
		const entry = lang + 6 + i * 2;
		if (entry + 2 > view.byteLength) break;
		const index = u16(view, entry);
		if (index >= featureCount) continue;
		const record = features + 2 + index * 6;
		if (!tags.includes(tagAt(view, record))) continue;
		const feature = offset16(view, features, record + 4);
		if (!feature) continue;
		for (let j = 0, size = u16(view, feature + 2); j < size; j++) {
			const entry = feature + 4 + j * 2;
			if (entry + 2 > view.byteLength) break;
			indices.add(u16(view, entry));
		}
	}
	return Array.from(indices).sort((a, b) => a - b);
}

function ligatureLookups(font: TrueTypeFont, tags: readonly string[]): LigatureLookups | undefined {
	const table = font.tables.get('GSUB');
	if (!table || table.length < 10) return undefined;
	const view = new DataView(font.data.buffer, font.data.byteOffset + table.offset, table.length);
	if (u16(view, 0) !== 1) return undefined;
	const list = offset16(view, 0, 8);
	if (!list) return undefined;
	const count = u16(view, list);
	const lookups: number[][] = [];
	for (const index of featureLookups(view, tags)) {
		if (index >= count) continue;
		const lookup = offset16(view, list, list + 2 + index * 2);
		const type = u16(view, lookup);
		if (!lookup || (type !== 4 && type !== 7)) continue;
		const subtables: number[] = [];
		for (let i = 0, n = u16(view, lookup + 4); i < n; i++) {
			const entry = lookup + 6 + i * 2;
			if (entry + 2 > view.byteLength) break;
			const sub = offset16(view, lookup, entry);
			if (!sub) continue;
			if (type === 4) subtables.push(sub);
			else if (u16(view, sub) === 1 && u16(view, sub + 2) === 4) {
				const extended = sub + u32(view, sub + 4);
				if (extended > sub && extended < view.byteLength) subtables.push(extended);
			}
		}
		if (subtables.length) lookups.push(subtables);
	}
	return lookups.length ? { view, lookups } : undefined;
}

/** Caches the direct lookups, including fonts that supply none of the requested features. */
const cached = new WeakMap<TrueTypeFont, Map<string, LigatureLookups | undefined>>();

function matchLigature(
	view: DataView,
	subtable: number,
	clusters: readonly GlyphCluster[],
	start: number,
	glyphCount: number,
): { glyph: number; length: number } | undefined {
	if (u16(view, subtable) !== 1) return undefined;
	const covered = offset16(view, subtable, subtable + 2);
	const index = covered ? coverage(view, covered, clusters[start]!.glyph) : -1;
	if (index < 0 || index >= u16(view, subtable + 4)) return undefined;
	const set = offset16(view, subtable, subtable + 6 + index * 2);
	if (!set) return undefined;
	for (let i = 0, count = u16(view, set); i < count; i++) {
		const entry = set + 2 + i * 2;
		if (entry + 2 > view.byteLength) break;
		const at = offset16(view, set, entry);
		if (!at) continue;
		const glyph = u16(view, at);
		const length = u16(view, at + 2);
		if (glyph === 0 || glyph >= glyphCount || length < 2 || start + length > clusters.length)
			continue;
		if (at + 4 + (length - 1) * 2 > view.byteLength) continue;
		let j = 1;
		while (j < length && clusters[start + j]!.glyph === u16(view, at + 4 + (j - 1) * 2)) j++;
		if (j === length) return { glyph, length };
	}
	return undefined;
}

/** Shape a Latin run with the selected GSUB features. Returns undefined when nothing changes. */
export function substituteLigatures(
	font: TrueTypeFont,
	text: string,
	tags: readonly string[],
): GlyphCluster[] | undefined {
	if (!tags.length || text.length < 2 || !/\p{Script=Latin}/u.test(text)) return undefined;
	let entries = cached.get(font);
	if (!entries) {
		entries = new Map();
		cached.set(font, entries);
	}
	const key = tags.join(',');
	if (!entries.has(key)) entries.set(key, ligatureLookups(font, tags));
	const found = entries.get(key);
	if (!found) return undefined;
	let clusters = Array.from(text, (char) => ({
		glyph: font.glyphFor(char === '\u00a0' ? 32 : char.codePointAt(0)!),
		text: char,
	}));
	if (clusters.some((cluster) => !cluster.glyph)) return undefined;
	const originalLength = clusters.length;
	for (const lookup of found.lookups) {
		const next: GlyphCluster[] = [];
		for (let start = 0; start < clusters.length; start++) {
			let match: ReturnType<typeof matchLigature>;
			for (const subtable of lookup) {
				match = matchLigature(found.view, subtable, clusters, start, font.glyphCount);
				if (match) break;
			}
			if (!match) next.push(clusters[start]!);
			else {
				const end = start + match.length;
				next.push({
					glyph: match.glyph,
					text: clusters
						.slice(start, end)
						.map((c) => c.text)
						.join(''),
				});
				start = end - 1;
			}
		}
		clusters = next;
	}
	return clusters.length === originalLength ? undefined : clusters;
}

export type FontGlyphCluster = GlyphCluster;

/** Standard ligatures used by the PDF writer. */
export function standardLatinLigatureClusters(
	font: TrueTypeFont,
	text: string,
): GlyphCluster[] | undefined {
	return substituteLigatures(font, text, ['liga']);
}
