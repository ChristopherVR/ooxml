import { coverageIndex } from './layout-coverage';
import type { TrueTypeFont } from './parse';

export interface FontGlyphCluster {
	glyph: number;
	text: string;
}

const u16 = (view: DataView, at: number) => (at + 2 <= view.byteLength ? view.getUint16(at) : 0);
const u32 = (view: DataView, at: number) => (at + 4 <= view.byteLength ? view.getUint32(at) : 0);
const LATIN = 0x6c61746e;
const DEFAULT_SCRIPT = 0x44464c54;
const LIGATURES = 0x6c696761;

function scriptTable(view: DataView, list: number): number | undefined {
	let fallback: number | undefined;
	for (let index = 0; index < u16(view, list); index++) {
		const entry = list + 2 + index * 6;
		const tag = u32(view, entry);
		if (tag === LATIN) return list + u16(view, entry + 4);
		if (tag === DEFAULT_SCRIPT) fallback = list + u16(view, entry + 4);
	}
	return fallback;
}

function standardLookups(view: DataView): number[][] {
	const script = scriptTable(view, u16(view, 4));
	if (script === undefined) return [];
	const defaultLanguage = u16(view, script);
	if (!defaultLanguage) return [];
	const language = script + defaultLanguage;
	const features = u16(view, 6);
	const lookups = u16(view, 8);
	const selected = new Set<number>();
	for (let i = 0; i < u16(view, language + 4); i++) {
		const featureIndex = u16(view, language + 6 + i * 2);
		if (featureIndex >= u16(view, features)) continue;
		const record = features + 2 + featureIndex * 6;
		if (u32(view, record) !== LIGATURES) continue;
		const feature = features + u16(view, record + 4);
		for (let j = 0; j < u16(view, feature + 2); j++) {
			const index = u16(view, feature + 4 + j * 2);
			if (index < u16(view, lookups)) selected.add(index);
		}
	}
	return [...selected]
		.sort((a, b) => a - b)
		.map((index) => {
			const lookup = lookups + u16(view, lookups + 2 + index * 2);
			const type = u16(view, lookup);
			const subtables: number[] = [];
			for (let i = 0; i < u16(view, lookup + 4); i++) {
				let subtable = lookup + u16(view, lookup + 6 + i * 2);
				if (type === 7) {
					if (u16(view, subtable) !== 1 || u16(view, subtable + 2) !== 4) continue;
					subtable += u32(view, subtable + 4);
				} else if (type !== 4) continue;
				if (u16(view, subtable) === 1) subtables.push(subtable);
			}
			return subtables;
		})
		.filter((subtables) => subtables.length > 0);
}

function readLigature(
	view: DataView,
	subtable: number,
	glyphs: readonly FontGlyphCluster[],
	start: number,
	maxGlyph: number,
): { glyph: number; count: number } | undefined {
	const first = glyphs[start];
	if (!first?.glyph) return undefined;
	const index = coverageIndex(view, subtable + u16(view, subtable + 2), first.glyph);
	if (index < 0 || index >= u16(view, subtable + 4)) return undefined;
	const set = subtable + u16(view, subtable + 6 + index * 2);
	for (let i = 0; i < u16(view, set); i++) {
		const entry = set + u16(view, set + 2 + i * 2);
		const glyph = u16(view, entry);
		const count = u16(view, entry + 2);
		if (glyph === 0 || glyph >= maxGlyph || count < 2 || start + count > glyphs.length) continue;
		let component = 1;
		while (
			component < count &&
			glyphs[start + component]?.glyph === u16(view, entry + 2 + component * 2)
		)
			component++;
		if (component === count) return { glyph, count };
	}
	return undefined;
}

/** Resolves the standard Latin GSUB ligatures while retaining their original text clusters. */
export function latinLigatureSubstitution(font: TrueTypeFont) {
	const table = font.tables.get('GSUB');
	if (!table || table.length < 10 || font.symbolEncoded) return undefined;
	const view = new DataView(font.data.buffer, font.data.byteOffset + table.offset, table.length);
	if (u16(view, 0) !== 1) return undefined;
	const lookups = standardLookups(view);
	if (!lookups.length) return undefined;
	return (input: readonly FontGlyphCluster[]): readonly FontGlyphCluster[] => {
		let glyphs = input;
		for (const subtables of lookups) {
			const substituted: FontGlyphCluster[] = [];
			for (let index = 0; index < glyphs.length;) {
				let ligature: ReturnType<typeof readLigature>;
				for (const table of subtables) {
					ligature = readLigature(view, table, glyphs, index, font.glyphCount);
					if (ligature) break;
				}
				if (ligature) {
					const { glyph, count } = ligature;
					const text = glyphs
						.slice(index, index + count)
						.map((cluster) => cluster.text)
						.join('');
					substituted.push({ glyph, text });
					index += count;
				} else substituted.push(glyphs[index++]!);
			}
			if (substituted.length < glyphs.length) glyphs = substituted;
		}
		return glyphs;
	};
}

const standardSubstitutions = new WeakMap<
	TrueTypeFont,
	ReturnType<typeof latinLigatureSubstitution>
>();

/** Returns glyphs with their source text when a standard Latin ligature forms. */
export function standardLatinLigatureClusters(font: TrueTypeFont, text: string) {
	if (!/\p{Script=Latin}/u.test(text)) return undefined;
	if (!standardSubstitutions.has(font))
		standardSubstitutions.set(font, latinLigatureSubstitution(font));
	const substitute = standardSubstitutions.get(font);
	if (!substitute) return undefined;
	const input = Array.from(text, (character) => {
		const code = character.codePointAt(0)!;
		return { glyph: font.glyphFor(code === 0xa0 || code < 32 ? 32 : code), text: character };
	});
	const output = substitute(input);
	return output === input ? undefined : output;
}
