import type { FontFallback } from '../font-table';
import {
	OFFICE_SYMBOL_COVERAGE,
	SYMBOL_BLOCK_END,
	SYMBOL_BLOCK_START,
} from '../../text/font-metrics/office-symbol-coverage.generated';
import { familyKeys, wordDefaultFaces, wordNamedDefaultFaces } from '../word-default-faces';
import { DEFAULT_FONT_FAMILY } from './units';

const decoded = new Map<string, readonly number[]>();

/** The flattened `[first, last]` ranges of `family`'s symbol coverage, if the table has it. */
function coverageOf(family: string): readonly number[] | undefined {
	const key = family.trim().toLowerCase();
	const cached = decoded.get(key);
	if (cached) return cached;
	const packed = OFFICE_SYMBOL_COVERAGE.get(key);
	if (!packed) return undefined;
	const ranges: number[] = [];
	let next = SYMBOL_BLOCK_START;
	for (const pair of packed.split(',')) {
		const [gap, span = '0'] = pair.split('.');
		const first = next + parseInt(gap!, 36);
		const last = first + parseInt(span, 36);
		ranges.push(first, last);
		next = last + 1;
	}
	decoded.set(key, ranges);
	return ranges;
}

function covers(ranges: readonly number[], code: number): boolean {
	let lo = 0;
	let hi = ranges.length / 2 - 1;
	while (lo <= hi) {
		const mid = (lo + hi) >> 1;
		if (code < ranges[mid * 2]!) hi = mid - 1;
		else if (code > ranges[mid * 2 + 1]!) lo = mid + 1;
		else return true;
	}
	return false;
}

/** The Office font whose characters Word draws `family` with: itself, its alternate or Word's default face. */
function wordFace(family: string, fallback?: FontFallback): string | undefined {
	const keys = familyKeys(family, fallback);
	const named = wordNamedDefaultFaces(keys);
	if (named) return named[0];
	const name = family.trim().toLowerCase();
	if (OFFICE_SYMBOL_COVERAGE.has(name)) return name;
	const alternate = fallback?.alternate?.trim().toLowerCase();
	if (alternate && OFFICE_SYMBOL_COVERAGE.has(alternate)) return alternate;
	return wordDefaultFaces(keys, fallback)?.[0];
}

const SEGOE_UI_SYMBOL = 'Segoe UI Symbol';
const MS_GOTHIC = 'MS Gothic';
/** Miscellaneous Symbols and Dingbats go to Segoe UI Symbol even when Arial has them. */
const SYMBOL_FACES = [SEGOE_UI_SYMBOL];
/** Other symbol blocks: Arial, Cambria Math, MS Gothic, then Segoe UI Symbol. */
const SHAPE_FACES = ['Arial', 'Cambria Math', MS_GOTHIC, SEGOE_UI_SYMBOL];
/**
 * The faces whose symbols Word draws in MS Gothic. Beside other fonts Word takes Yu Gothic ("⑴")
 * or MS Mincho ("━") instead (Times New Roman, Cambria, Courier New, Consolas and an unknown font
 * drawn with Cambria), whose lines are not modelled: such a symbol stays in the run's font.
 */
const GOTHIC_BASES = new Set(['calibri', 'arial']);

/**
 * The family Word draws `char` with, and lays its line out on, when the run's font lacks it, or
 * `undefined` when the font has it, Word draws it in none of its fallback faces, or nothing is
 * known about the font. Only the symbol blocks (U+2190-U+2BFF) of fonts Word has.
 * R-repli-symboles and R-repli-symboles-2 (Calibri, Calibri Light, Arial, Times New Roman,
 * Cambria, Verdana, Gill Sans MT and an unknown font Word draws with Calibri; 72 pt): a
 * Miscellaneous Symbol or Dingbat goes to Segoe UI Symbol ("✓ ☐ ★ ➢ ⚠ ☀ ♡", also "♦ ☺" that Arial
 * and Times New Roman have; 1.33 em); any other symbol to Arial ("■ ▪ ► ═ █"), else Cambria Math
 * ("◆ ⇒ ↚ ∄ ⌀ ① ⋅ ⟂ ⬆", Cambria's 1.172 em: M-143's heading labels), else MS Gothic ("⑴ ━ ▂"),
 * else Segoe UI Symbol ("⬀ ⌫"). The Word probe of `__fixtures__/word-symbol-fallback/` (Word
 * 16.0.20625, Windows build 26300: Calibri, Arial, Times New Roman, Cambria, Courier New,
 * Consolas and an unknown font, 11 to 36 pt, the faces read from Word's PDF) holds that order for
 * every base font, a monospaced one included, except the MS Gothic step (`GOTHIC_BASES`).
 */
export function wordSymbolFallbackFamily(
	char: string,
	family: string | undefined,
	fallback?: FontFallback,
): string | undefined {
	const code = char.codePointAt(0)!;
	if (code < SYMBOL_BLOCK_START || code > SYMBOL_BLOCK_END) return undefined;
	const face = wordFace(family?.trim() || DEFAULT_FONT_FAMILY, fallback);
	const own = face && coverageOf(face);
	if (!own || covers(own, code)) return undefined;
	const faces = code >= 0x2600 && code <= 0x27bf ? SYMBOL_FACES : SHAPE_FACES;
	const found = faces.find((name) => {
		const ranges = coverageOf(name);
		return ranges && covers(ranges, code);
	});
	return found === MS_GOTHIC && !GOTHIC_BASES.has(face.trim().toLowerCase()) ? undefined : found;
}
