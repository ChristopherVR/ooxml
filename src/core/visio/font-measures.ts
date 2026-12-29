// What the lines of a text need to know of its fonts (`run-measures.ts` says which texts), loaded
// with the first of them. It imports nothing but its table, so it cuts no shared code into pieces.
import { VISIO_FONT_MEASURES } from '../text/font-metrics/visio-font-measures.generated';
import { VISIO_LINE_MEASURES } from '../text/font-metrics/visio-line-measures.generated';
import type { VisioLetterLines, VisioParagraph, VisioTextRun } from './model';

type Measures = readonly number[];
const FACES = new Map<string, Measures>();
/** The fonts whose missing ideographs and kana are drawn in Yu Gothic, not MS Gothic. */
const WITH_YU_GOTHIC = new Set<string>();
for (const row of VISIO_FONT_MEASURES) {
	const [numbers, names] = row.split(':') as [string, string];
	const measures = numbers.split(' ').map((value) => Number(value) / 1000);
	for (const marked of names.split(',')) {
		const name = marked.replace('~', '');
		FACES.set(name, measures);
		if (name !== marked) WITH_YU_GOTHIC.add(name);
	}
}
const LINES = new Map<string, VisioLetterLines>();
for (const row of VISIO_LINE_MEASURES) {
	const [numbers, names] = row.split(':') as [string, string];
	const measures = numbers.split(' ').map((value) => Number(value) / 1000);
	for (const name of names.split(',')) LINES.set(name, measures as unknown as VisioLetterLines);
}

/** What Visio 16 draws a font with that is not installed, whatever the drawing's default font. */
const MISSING_FONT = 'calibri';

const JAPANESE = /^(ms (p|ui )?gothic|yu gothic)/;
const EAST_ASIAN = /^(ms (p|ui )?gothic|yu gothic|malgun|n?simsun$|microsoft (yahei|jhenghei))/;

/**
 * Sets what is known of the fonts of a text's runs. Visio draws text in Calibri when its font is not
 * installed (`missing-font-position-native.md`), so a font that is not in the table gets the numbers of
 * Calibri. Chinese, Japanese or Korean text in such a font stays unknown: Windows picks its font.
 * `eastAsian` tells whether a text has, or can get, Chinese, Japanese or Korean characters. Those are
 * in the font of the run where it is a font for them. Else Hangul is in Malgun Gothic, and the
 * others are in the run's `Char.AsianFont`, a Chinese or Korean one for its ideographs only, or in the
 * font Windows picks. An Asian font that is not in the table counts as one that is not installed.
 * `lined` tells which runs get to know where their lines, or their letters in vertical text, are.
 */
export function setFontMeasures(
	runs: readonly VisioTextRun[],
	eastAsian: (text: string) => boolean,
	lined: (run: VisioTextRun) => boolean = () => false,
): void {
	for (const run of runs) {
		const named = run.fontFamily.trim().toLowerCase();
		if (!FACES.has(named) && eastAsian(run.text)) continue;
		const own = FACES.has(named) ? named : MISSING_FONT;
		const asian = run.asianFontFamily?.trim().toLowerCase() ?? '';
		const face = `|${run.bold ? 'b' : ''}${run.italic ? 'i' : ''}`;
		const measuresOf = (name: string) => FACES.get(name + face) ?? FACES.get(name);
		const linesOf = (name: string) => LINES.get(name + face) ?? LINES.get(name);
		const lines = lined(run) && linesOf(own);
		if (lines) run.letterLines = lines;
		const measures = measuresOf(own);
		if (!measures) continue;
		// The table says why these three have defaults.
		const [ascent, rise = 0.3, drop = 0.14, size = measures[1] ? 0.65 : 0.667] = measures;
		run.ascent = ascent!;
		if (eastAsian(run.text)) {
			const fallback = WITH_YU_GOTHIC.has(own) ? 'yu gothic' : 'ms gothic';
			const drawnIn = (fonts: RegExp) => {
				const name = EAST_ASIAN.test(own) ? own : fonts.test(asian) ? asian : fallback;
				return FACES.has(name) ? name : fallback;
			};
			const han = drawnIn(EAST_ASIAN),
				kana = drawnIn(JAPANESE);
			run.hanAscent = measuresOf(han)![0]!;
			run.kanaAscent = measuresOf(kana)![0]!;
			run.hangulAscent = measuresOf('malgun gothic')![0]!;
			if (lines) {
				run.hanLines = linesOf(han) ?? lines;
				run.kanaLines = linesOf(kana) ?? lines;
				run.hangulLines = linesOf('malgun gothic') ?? lines;
			}
		}
		if (run.position) {
			run.positionSize = size;
			run.positionShift = run.position === 'superscript' ? rise : -drop;
		}
	}
}

/**
 * Sets what is known of the font Visio draws a bullet with. A built-in one has a font of its own, and
 * a character of the user's own that of the text.
 */
export function setBulletMeasure(
	bullet: NonNullable<VisioParagraph['bullet']>,
	eastAsian: (text: string) => boolean,
): void {
	const { text, fontFamily } = bullet.glyph ?? bullet;
	const named = FACES.get(fontFamily.trim().toLowerCase());
	// An Asian character in a font that is not known of stays unknown, as in a run.
	if (named || !eastAsian(text)) bullet.ascent = (named ?? FACES.get(MISSING_FONT)!)[0]!;
}
