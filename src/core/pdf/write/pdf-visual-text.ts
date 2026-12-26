/** Text in drawing order, for the invisible layer; loaded only with a page that needs the layer. */
import { bidiVisualOrder, visualBidiText } from '../../text/bidi';
import { bidiLevels, firstStrongDirection } from '../../text/bidi-levels';
import { needsBidi, withoutBidiControls } from '../../text/bidi-scan';

/** Characters that PDF/A does not let a font map back to: a byte order mark and noncharacters. */
const UNMAPPED = /[\0\uFEFF\uFFFE\uFFFF]/gu;

/**
 * `source` in the order it is drawn from left to right. Readers take glyphs in that order and put
 * right-to-left words back into reading order themselves.
 */
export function visualText(source: string): string {
	const text = withoutBidiControls(source.replace(UNMAPPED, ''));
	if (!needsBidi(text)) return text;
	const levels = bidiLevels(text, firstStrongDirection(text) ?? 'ltr');
	const parts: { level: number; text: string }[] = [];
	for (let index = 0; index < text.length; index++) {
		const last = parts.at(-1);
		if (last?.level === levels[index]) last!.text += text[index];
		else parts.push({ level: levels[index]!, text: text[index]! });
	}
	return bidiVisualOrder(parts.map((part) => part.level))
		.map((index) => visualBidiText(parts[index]!.text, parts[index]!.level % 2 ? 'rtl' : 'ltr'))
		.join('');
}
