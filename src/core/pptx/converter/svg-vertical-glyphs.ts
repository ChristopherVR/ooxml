// Its own module: loaded on demand with `svg-vertical-text.ts`.
import {
	officeFontLeadingEm,
	officeFontVerticalMetrics,
} from '../../text/font-metrics/vertical-metrics';

/** Brackets, dashes and the like that vertical text turns with the line (UAX #50, `Tr`). */
const TURNED =
	/^[\u3008-\u3011\u3014-\u301F\u3030\u30A0\u30FC\uFF08\uFF09\uFF0D\uFF1A-\uFF1E\uFF3B\uFF3D\uFF3F\uFF5B-\uFF60\uFFE3]/u;
/** PowerPoint keeps these upright in a stack. */
const STACK_UPRIGHT = /^[\uFF1A\uFF1B]/u;
const STOPS = /^[\u3001\u3002\uFF0C\uFF0E]/u;
const STACK_STOPS = /^[\u3001\u3002]/u;
const SMALL_KANA =
	/^[\u3041\u3043\u3045\u3047\u3049\u3063\u3083\u3085\u3087\u308E\u3095\u3096\u30A1\u30A3\u30A5\u30A7\u30A9\u30C3\u30E3\u30E5\u30E7\u30EE\u30F5\u30F6]/u;

/**
 * A character set in its vertical form, one em long: `turned` with the line, or `moved` into the
 * upper right corner of its cell. In a stack every other character has a whole cell to itself.
 */
export function isVerticalForm(
	character: string,
	stacked: boolean,
): 'turned' | 'moved' | undefined {
	if (TURNED.test(character) && !(stacked && STACK_UPRIGHT.test(character))) return 'turned';
	return (stacked ? STACK_STOPS : STOPS).test(character) ? 'moved' : undefined;
}

/**
 * The East Asian fonts whose vertical metrics are not those of a plain em box: how far to the right
 * of the column centre their glyphs stand, the baseline below the start of the cell, and how far a
 * full stop moves up, all in em. From the fonts' own `vmtx` and `OS/2` tables, and seen in the output.
 */
const EAST_ASIAN_FONTS: readonly [name: RegExp, across: number, baseline: number, stop: number][] =
	[
		[/^yu (?:gothic|mincho)/iu, 0.039, 0.88, 0.64],
		[/^(?:ms |n?simsun|simhei|gulim|batang)/iu, 0, 0.859, 0.64],
		[/^microsoft yahei/iu, -0.152, 0.85, 0.36],
		[/^microsoft jhenghei/iu, -0.021, 0.88, 0.36],
		[/^malgun gothic/iu, -0.124, 0.917, 0.64],
	];

export interface VerticalCell {
	/** The height of the cell in a stack, which is also how wide it makes the column. */
	height: number;
	/** The baseline below the top of a stacked cell. */
	baseline: number;
	/** How far left of the column centre the baseline of the same font lies in turned text. */
	middle: number;
	/** The font's own line height, which a highlight covers. */
	band: number;
	/** The centre of an upright East Asian character, to the right of the column centre. */
	across: (character: string) => number;
	/** Its baseline below the start of its em box. */
	along: (character: string) => number;
}

/** What a font without known metrics is taken for: an em box, or Arial's. */
const EM_BOX = { ascent: 0.88, descent: 0.12 };
const LATIN = { ascent: 0.9053, descent: 0.2119 };

export function verticalCell(families: string, size: number, eastAsian = false): VerticalCell {
	const family = families
		.split(',')[0]!
		.trim()
		.replace(/^["']|["']$/gu, '');
	const { ascent, descent } = officeFontVerticalMetrics(family) ?? (eastAsian ? EM_BOX : LATIN);
	const height = ascent + descent;
	const above = Math.max(height / 6, 1.5 * officeFontLeadingEm(family));
	const [, across, origin, stop] = EAST_ASIAN_FONTS.find(([name]) => name.test(family)) ?? [
		family,
		0,
		EM_BOX.ascent,
		0.64,
	];
	return {
		height: (above + height) * size,
		baseline: (above + ascent) * size,
		middle: ((ascent - descent) / 2) * size,
		band: height * size,
		across: (character) =>
			(across + (STOPS.test(character) ? 0.6 : SMALL_KANA.test(character) ? 0.11 : 0)) * size,
		along: (character) =>
			(origin - (STOPS.test(character) ? stop : SMALL_KANA.test(character) ? 0.11 : 0)) * size,
	};
}
