import type { LayoutRun } from './input';
import type { LayoutReviewOptions } from './review-display';
import { fontOf } from './paragraph-tokens';

const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

/** Preserves the source character positions when a run needs more than one font. */
export function runsWithGlyphFallback(
	run: LayoutRun,
	choose: LayoutReviewOptions['fontForGrapheme'],
): LayoutRun[] {
	if (
		!choose ||
		run.hidden ||
		run.synthetic ||
		run.marker ||
		run.object ||
		!run.text ||
		/^[\x00-\x7f]*$/.test(run.text) ||
		(run.sourceLength !== undefined && run.sourceLength !== run.text.length)
	)
		return [run];
	const font = fontOf(run);
	const groups: { family: string; text: string }[] = [];
	for (const { segment } of graphemes.segment(run.text)) {
		const family = choose(segment, font) ?? font.family;
		const last = groups.at(-1);
		if (last?.family === family) last.text += segment;
		else groups.push({ family, text: segment });
	}
	if (groups.length === 1 && groups[0]?.family === font.family) return [run];
	const { breakAfter, fontFallback, ...style } = run;
	return groups.map(({ family, text }, index) => ({
		...style,
		text,
		fontFamily: family,
		...(family === font.family
			? {}
			: { authoredFontFamily: run.authoredFontFamily ?? font.family }),
		sourceLength: text.length,
		...(family === font.family && fontFallback ? { fontFallback } : {}),
		...(index === groups.length - 1 && breakAfter ? { breakAfter } : {}),
	}));
}
