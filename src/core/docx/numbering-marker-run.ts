import type { RunFormatting } from './run-style-model';
import type { NumberingMarkerFormat } from './numbering-model';

/** The decorations Word 16 draws on a list number. */
export interface ListNumberDecoration {
	underline?: true;
	strike?: true;
	doubleStrike?: true;
	caps?: true;
	/** A named highlight colour; Word paints it under the number and its tab up to the text. */
	highlight?: Exclude<NonNullable<RunFormatting['highlight']>, 'none'>;
}

/**
 * How a list number is decorated, as measured in Word 16's PDF output: strikethrough, double
 * strikethrough, all caps and highlight come from the level's `w:rPr` over the paragraph mark's
 * run properties, underline only from the level (a paragraph mark's underline never reaches the
 * number), and small caps never apply.
 */
export function listNumberDecoration(
	mark: Pick<RunFormatting, 'strike' | 'doubleStrike' | 'caps' | 'highlight'>,
	level: NumberingMarkerFormat | undefined,
): ListNumberDecoration {
	const decoration: ListNumberDecoration = {};
	if (level?.underline) decoration.underline = true;
	if (level?.strike ?? mark.strike) decoration.strike = true;
	if (level?.doubleStrike ?? mark.doubleStrike) decoration.doubleStrike = true;
	if (level?.caps ?? mark.caps) decoration.caps = true;
	if (mark.highlight && mark.highlight !== 'none') decoration.highlight = mark.highlight;
	return decoration;
}
