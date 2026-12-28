import { lineBreakingLanguages, proofingLanguages } from './languages';
import type { VisioTextRun } from './model';
import { number, type Cells, type Report } from './sheet';

/** `Char.Case`: Visio 16 draws no other value than these (a 3 shows plain text). */
const CASES = [undefined, 'all-caps', 'initial-caps'] as const;
/** `Char.Style` bit of Small caps (Visio 16: TEXTWIDTH and its PDF export), which wins over `Case`. */
const SMALL_CAPS_BIT = 8;
/** The widest letters Visio 16 reads from a file: it takes any larger scale, or a negative one, for 100%. */
export const MAX_FONT_SCALE = 6.5535;
/** The narrowest letters its dialog offers. Below that a file has no letters to see in Visio either. */
export const MIN_FONT_SCALE = 0.01;
const POSITIONS = [undefined, 'superscript', 'subscript'] as const;

/** `Char.LangID` as a Windows language identifier: Visio 16 saves the tag (`ja-JP`), older files the number. */
function languageOf(cells: Cells, report: Report): number {
	const tag = cells.get('LangID')?.value?.trim().toLowerCase();
	if (!tag || !/^[a-z]{2,3}(-|$)/.test(tag)) return number(cells, 'LangID', 0, report);
	return (
		[...proofingLanguages, ...lineBreakingLanguages].find((item) => item.tag.toLowerCase() === tag)
			?.id ?? 0
	);
}

/** Character cells beyond font, size, colour and style bits; omitted at their defaults. */
export function characterExtras(
	cells: Cells,
	report: Report,
): Pick<
	VisioTextRun,
	| 'letterSpacing'
	| 'fontScale'
	| 'position'
	| 'textCase'
	| 'language'
	| 'doubleUnderline'
	| 'doubleStrikethrough'
	| 'overline'
> {
	const on = (name: string) => number(cells, name, 0, report) !== 0;
	const spacing = number(cells, 'Letterspace', 0, report);
	const scale = number(cells, 'FontScale', 1, report);
	const textCase =
		number(cells, 'Style', 0, report) & SMALL_CAPS_BIT
			? 'small-caps'
			: CASES[number(cells, 'Case', 0, report)];
	const position = POSITIONS[number(cells, 'Pos', 0, report)];
	const language = languageOf(cells, report);
	return {
		...(spacing && Math.abs(spacing) <= 22 ? { letterSpacing: spacing } : {}),
		...(scale >= 0 && scale <= MAX_FONT_SCALE && scale !== 1
			? { fontScale: Math.max(scale, MIN_FONT_SCALE) }
			: {}),
		...(on('DblUnderline') ? { doubleUnderline: true } : {}),
		...(on('DoubleStrikethrough') ? { doubleStrikethrough: true } : {}),
		...(on('Overline') ? { overline: true } : {}),
		...(textCase ? { textCase } : {}),
		...(position ? { position } : {}),
		...(Number.isSafeInteger(language) && language > 0 && language <= 0xffff ? { language } : {}),
	};
}
