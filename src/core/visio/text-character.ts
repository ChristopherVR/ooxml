import { proofingLanguages } from './languages';
import type { VisioTextRun } from './model';
import { number, type Cells, type Report } from './sheet';

/** `Char.Case`: Visio 16 draws no other value than these (a 3 shows plain text). */
const CASES = [undefined, 'all-caps', 'initial-caps'] as const;
/** `Char.Style` bit of Small caps (Visio 16: TEXTWIDTH and its PDF export), which wins over `Case`. */
const SMALL_CAPS_BIT = 8;
const POSITIONS = [undefined, 'superscript', 'subscript'] as const;

/** Chinese languages beyond the ones the Text dialog offers: their text breaks as Chinese too. */
const CHINESE = [
	{ id: 3076, tag: 'zh-HK' },
	{ id: 5124, tag: 'zh-MO' },
	{ id: 4100, tag: 'zh-SG' },
];
/** `Char.LangID` as a Windows language identifier: Visio 16 saves the tag (`ja-JP`), older files the number. */
function languageOf(cells: Cells, report: Report): number {
	const tag = cells.get('LangID')?.value?.trim().toLowerCase();
	if (!tag || !/^[a-z]{2,3}(-|$)/.test(tag)) return number(cells, 'LangID', 0, report);
	return [...proofingLanguages, ...CHINESE].find((item) => item.tag.toLowerCase() === tag)?.id ?? 0;
}

/** Character cells beyond font, size, colour and style bits; omitted at their defaults. */
export function characterExtras(
	cells: Cells,
	report: Report,
): Pick<VisioTextRun, 'letterSpacing' | 'position' | 'textCase' | 'language'> {
	const spacing = number(cells, 'Letterspace', 0, report);
	const textCase =
		number(cells, 'Style', 0, report) & SMALL_CAPS_BIT
			? 'small-caps'
			: CASES[number(cells, 'Case', 0, report)];
	const position = POSITIONS[number(cells, 'Pos', 0, report)];
	const language = languageOf(cells, report);
	return {
		...(spacing && Math.abs(spacing) <= 22 ? { letterSpacing: spacing } : {}),
		...(textCase ? { textCase } : {}),
		...(position ? { position } : {}),
		...(Number.isSafeInteger(language) && language > 0 && language <= 0xffff ? { language } : {}),
	};
}
