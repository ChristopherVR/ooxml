/**
 * Word draws consecutive paragraphs with identical borders (`w:pBdr`) as one box: the top line
 * only above the first, the bottom line only below the last, the sides and shading along the
 * whole group, and the `between` line (if any) between its paragraphs. Print Layout and Draft
 * share these rules; each view supplies its own comparison key and draws the result.
 */

/** How a paragraph joins the neighbours of its border group. */
export interface ParagraphBorderJoin {
	/** The previous paragraph is in the same group: no top line (or the `between` line). */
	readonly joinPrevious: boolean;
	/** The next paragraph is in the same group: no bottom line. */
	readonly joinNext: boolean;
}

/**
 * Which neighbours each paragraph joins, from one comparison key per paragraph: equal keys next
 * to each other form a group, and `undefined` (no borders, or not a paragraph) never groups.
 */
export function paragraphBorderJoins(keys: readonly (string | undefined)[]): ParagraphBorderJoin[] {
	return keys.map((key, index) => ({
		joinPrevious: key !== undefined && keys[index - 1] === key,
		joinNext: key !== undefined && keys[index + 1] === key,
	}));
}

/** The sides a paragraph of a border group draws. */
export interface GroupedBorderSides<Line> {
	top?: Line;
	bottom?: Line;
	left?: Line;
	right?: Line;
}

/**
 * The sides a paragraph draws inside its group: without the bottom line when the next paragraph
 * joins, and with the `between` line (or nothing) instead of the top line when it follows one.
 */
export function groupedBorderSides<Line>(
	borders: GroupedBorderSides<Line> | undefined,
	between: Line | undefined,
	join: ParagraphBorderJoin,
): GroupedBorderSides<Line> {
	const sides: GroupedBorderSides<Line> = { ...borders };
	if (join.joinNext) delete sides.bottom;
	if (join.joinPrevious) {
		if (between) sides.top = between;
		else delete sides.top;
	}
	return sides;
}
