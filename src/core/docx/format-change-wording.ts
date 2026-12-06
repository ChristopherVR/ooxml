// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
/** Word's names for styles, languages, borders and list formats in formatting-change balloons. */
import type { Paragraph } from './model';
import type { NumberingCatalog } from './numbering-model';
import { resolveNumberingLevel } from './numbering-parse';

const number = (value: number) => String(Number(value.toFixed(2)));
const inches = (twips: number) => `${number(twips / 1440)}"`;
const title = (value: string) =>
	value.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/^./, (c) => c.toUpperCase());

/** A built-in style's stored lower-case name ("heading 1") as Word's interface shows it. */
export function styleName(name: string): string {
	if (name !== name.toLowerCase()) return name;
	return name.replace(/\b(toc|[a-z])/g, (word) => (word === 'toc' ? 'TOC' : word.toUpperCase()));
}

/** A language tag as Word names it: `fr-FR` is "French (France)". */
export function languageName(tag: string): string {
	try {
		return new Intl.DisplayNames(['en'], { type: 'language' }).of(tag) ?? tag;
	} catch {
		return tag;
	}
}

export const BORDER_STYLES: Record<string, string> = {
	single: 'Single solid line',
	double: 'Double solid lines',
	dotted: 'Dotted',
	dashed: 'Dashed',
	thick: 'Single solid line',
};

const NUMBERING_STYLES: Record<string, string> = {
	decimal: '1, 2, 3, …',
	lowerLetter: 'a, b, c, …',
	upperLetter: 'A, B, C, …',
	lowerRoman: 'i, ii, iii, …',
	upperRoman: 'I, II, III, …',
};

/** "Bulleted + Level: 1 + Aligned at: 0.25\" + Indent at: 0.5\"", as Word words a list change. */
export function numberingItem(
	paragraph: Paragraph,
	styles: { numberingCatalog?: NumberingCatalog },
): string {
	const numbering = paragraph.numbering;
	if (!numbering) return 'No bullets or numbering';
	const definition =
		styles.numberingCatalog &&
		resolveNumberingLevel(styles.numberingCatalog, String(numbering.numId), numbering.level);
	const parts = [
		definition?.numFmt === 'bullet' ? 'Bulleted' : 'Numbered',
		`Level: ${numbering.level + 1}`,
	];
	const style = definition && NUMBERING_STYLES[definition.numFmt];
	if (definition && style)
		parts.push(
			`Numbering Style: ${style}`,
			`Start at: ${definition.start}`,
			`Alignment: ${title(definition.lvlJc ?? 'left')}`,
		);
	if (definition?.indentLeftTwips !== undefined) {
		const indent = definition.indentLeftTwips;
		const hanging = definition.hangingTwips ?? 0;
		const first = definition.firstLineTwips ?? 0;
		parts.push(`Aligned at: ${inches(indent - hanging + first)}`, `Indent at: ${inches(indent)}`);
	}
	return parts.join(' + ');
}

interface Indents {
	left: number;
	right: number;
	hanging: number;
	firstLine: number;
}

/** The paragraph's indents with its list level's beneath its own, as Word measures them. */
function indentsOf(paragraph: Paragraph, numberingCatalog?: NumberingCatalog): Indents {
	const level =
		paragraph.numbering && numberingCatalog
			? resolveNumberingLevel(
					numberingCatalog,
					String(paragraph.numbering.numId),
					paragraph.numbering.level,
				)
			: undefined;
	const own = paragraph.hangingTwips !== undefined || paragraph.firstLineTwips !== undefined;
	return {
		left: paragraph.indentLeftTwips ?? paragraph.indentStartTwips ?? level?.indentLeftTwips ?? 0,
		right: paragraph.indentRightTwips ?? paragraph.indentEndTwips ?? 0,
		hanging: (own ? paragraph.hangingTwips : level?.hangingTwips) ?? 0,
		firstLine: (own ? paragraph.firstLineTwips : level?.firstLineTwips) ?? 0,
	};
}

/**
 * "Indent: Left: 0.25", Hanging: 0.25"", as Word 16 words an indent change: its Left is where a
 * hanging paragraph's first line starts, and a change of list says nothing of the indents the list
 * brings (measured with Revisions(i).FormatDescription).
 */
export function indentItem(
	before: Paragraph,
	after: Paragraph,
	styles: { numberingCatalog?: NumberingCatalog },
): string | undefined {
	if (JSON.stringify(before.numbering) !== JSON.stringify(after.numbering)) return undefined;
	const old = indentsOf(before, styles.numberingCatalog);
	const next = indentsOf(after, styles.numberingCatalog);
	const items: string[] = [];
	if (old.left - old.hanging !== next.left - next.hanging || old.left !== next.left)
		items.push(`Left: ${inches(next.left - next.hanging)}`);
	if (old.right !== next.right) items.push(`Right: ${inches(next.right)}`);
	if (old.hanging !== next.hanging || old.firstLine !== next.firstLine)
		items.push(
			next.hanging ? `Hanging: ${inches(next.hanging)}` : `First line: ${inches(next.firstLine)}`,
		);
	return items.length ? `Indent: ${items.join(', ')}` : undefined;
}
