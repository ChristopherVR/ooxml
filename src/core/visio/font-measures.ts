// What the lines of a text need to know of its fonts (`run-measures.ts` says which texts), loaded
// with the first of them. It imports nothing but its table, so it cuts no shared code into pieces.
import { VISIO_FONT_MEASURES } from '../text/font-metrics/visio-font-measures.generated';
import type { VisioTextRun } from './model';

type Measures = readonly number[];
const FACES = new Map<string, Measures>();
for (const row of VISIO_FONT_MEASURES) {
	const [numbers, names] = row.split(':') as [string, string];
	const measures = numbers.split(' ').map((value) => Number(value) / 1000);
	for (const name of names.split(',')) FACES.set(name, measures);
}

const measuresOf = (family: string, bold = false, italic = false): Measures | undefined => {
	const name = family.trim().toLowerCase();
	const face = `${bold ? 'b' : ''}${italic ? 'i' : ''}`;
	return (face && FACES.get(`${name}|${face}`)) || FACES.get(name);
};

const HANGUL = /[\u1100-\u11ff\u3130-\u318f\ua960-\ua97f\uac00-\ud7ff]/;
const KANA = /[\u3040-\u30ff]/;
const KOREAN_FONT = /^malgun gothic/i;
const CHINESE_OR_JAPANESE_FONT =
	/^(ms (p|ui )?gothic|n?simsun$|yu gothic|microsoft (yahei|jhenghei))/i;

/**
 * The font Visio 16 takes Chinese, Japanese and Korean characters of a run from: the run's own where
 * it has them, else its `Char.AsianFont`, else MS Gothic, or Malgun Gothic for Hangul.
 */
function eastAsianAscent(run: VisioTextRun): number | undefined {
	const hangul = HANGUL.test(run.text);
	const has = (family: string) =>
		hangul
			? KOREAN_FONT.test(family)
			: CHINESE_OR_JAPANESE_FONT.test(family) || (KOREAN_FONT.test(family) && !KANA.test(run.text));
	const family =
		[run.fontFamily, run.asianFontFamily ?? ''].find((name) => has(name.trim())) ??
		(hangul ? 'Malgun Gothic' : 'MS Gothic');
	return measuresOf(family, run.bold, run.italic)?.[0];
}

/**
 * Sets what is known of the fonts of a text's runs; a font that is not in the table stays unknown.
 * `eastAsian` tells whether a text has Chinese, Japanese or Korean characters.
 */
export function setFontMeasures(
	runs: readonly VisioTextRun[],
	eastAsian: (text: string) => boolean,
): void {
	for (const run of runs) {
		const measures = measuresOf(run.fontFamily, run.bold, run.italic);
		if (!measures) continue;
		// The table says why these three have defaults.
		const [ascent, rise = 0.3, drop = 0.14, size = measures[1] ? 0.65 : 0.667] = measures;
		run.ascent = ascent!;
		const asian = eastAsian(run.text) ? eastAsianAscent(run) : undefined;
		if (asian !== undefined) run.eastAsianAscent = asian;
		if (run.position) {
			run.positionSize = size;
			run.positionShift = run.position === 'superscript' ? rise : -drop;
		}
	}
}
