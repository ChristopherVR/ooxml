import type { ParagraphFormatting } from '../model-paragraph';
import type { ParagraphListLabel } from '../numbering-model';
import { paragraphBorderJoins } from '../paragraph-border-groups';
import type { ParagraphBoxGroup } from './table-render';
import { jsonOf } from './json-values';

/** One paragraph of the editor's flow, as the border grouping compares it. */
export interface ParagraphBoxInput {
	readonly formatting: Pick<
		ParagraphFormatting,
		| 'borders'
		| 'frame'
		| 'indentLeftTwips'
		| 'indentRightTwips'
		| 'indentStartTwips'
		| 'indentEndTwips'
		| 'hangingTwips'
		| 'spacingBeforeTwips'
		| 'spacingAfterTwips'
	>;
	readonly label?: Pick<ParagraphListLabel, 'indentLeftTwips' | 'hangingTwips'> | undefined;
	/** Spacing after contextual spacing, where it differs from the formatting's own. */
	readonly contextual?: { beforeTwips?: number; afterTwips?: number };
	/** The next input is this paragraph's next sibling in the same container. */
	readonly adjacentToNext: boolean;
}

/** How the editor draws a paragraph of a border group. */
export interface ParagraphBoxGroupView {
	/** Passed to `paragraphBoxCss`. */
	readonly box: ParagraphBoxGroup;
	/** Margins that replace the paragraph's spacing: the spacing inside the box is padding. */
	readonly spacing: { beforeTwips?: number; afterTwips?: number };
}

const VISIBLE = (style: string | undefined) =>
	Boolean(style) && style !== 'none' && style !== 'nil';

/** The drawn box: its lines and both edges, so only paragraphs Word would join compare equal. */
function groupKey({ formatting, label }: ParagraphBoxInput): string | undefined {
	const borders = formatting.borders;
	if (!borders || !Object.values(borders).some((side) => VISIBLE(side?.style))) return undefined;
	const start = formatting.indentStartTwips ?? formatting.indentLeftTwips ?? label?.indentLeftTwips;
	const end = formatting.indentEndTwips ?? formatting.indentRightTwips;
	// A hanging first line pulls the box's start edge out with it (#584).
	const hanging = formatting.hangingTwips ?? label?.hangingTwips ?? 0;
	return jsonOf([borders, (start ?? 0) - hanging, end ?? 0, formatting.frame ?? null]);
}

const twipsPx = (twips: number) => twips / 15;

/**
 * Border groups of the editor's continuous (Draft) flow: consecutive sibling paragraphs with the
 * same borders and edges share one box, as Print Layout draws them (`groupParagraphBorders`).
 * The editor collapses adjacent spacing to the larger value, so the gap between two grouped
 * paragraphs moves into the box as padding under the upper one. Paragraphs outside a group get
 * `undefined`.
 */
export function paragraphBoxGroups(
	paragraphs: readonly ParagraphBoxInput[],
): (ParagraphBoxGroupView | undefined)[] {
	let run = 0;
	const keys = paragraphs.map((paragraph) => {
		const key = groupKey(paragraph);
		const id = key === undefined ? undefined : `${run}:${key}`;
		if (!paragraph.adjacentToNext) run++;
		return id;
	});
	const before = (index: number) => {
		const paragraph = paragraphs[index]!;
		return paragraph.contextual?.beforeTwips ?? paragraph.formatting.spacingBeforeTwips ?? 0;
	};
	const after = (index: number) => {
		const paragraph = paragraphs[index]!;
		return paragraph.contextual?.afterTwips ?? paragraph.formatting.spacingAfterTwips ?? 0;
	};
	return paragraphBorderJoins(keys).map((join, index) => {
		if (!join.joinPrevious && !join.joinNext) return undefined;
		const gapTwips = join.joinNext ? Math.max(after(index), before(index + 1)) : 0;
		return {
			box: {
				...join,
				...(gapTwips ? { insideBelowPx: twipsPx(gapTwips) } : {}),
			},
			spacing: {
				...(join.joinPrevious ? { beforeTwips: 0 } : {}),
				...(join.joinNext ? { afterTwips: 0 } : {}),
			},
		};
	});
}
