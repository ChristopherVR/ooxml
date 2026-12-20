import { PIXELS_PER_INCH, TWIPS_PER_INCH, TWIPS_PER_POINT } from '../../units/constants';
import type { DocumentModel, ParagraphFormatting } from '../index';
import { paragraphBorderJoins, groupedBorderSides } from '../paragraph-border-groups';
import { percentageShadingColor } from '../percentage-shading';
import { resolveThemeColorReference } from '../theme-color';
import { border, cssHex } from './adapt-table';
import type {
	LayoutBlock,
	LayoutParagraph,
	LayoutParagraphBorder,
	LayoutParagraphBorders,
} from './input';
import { resolveIndents } from './paragraph-tokens';
import { pxToTwips } from './units';

const pointsToPx = (points: number) => (points * 96) / 72;

/** Word draws compound borders in steps of 0.12 pt (1/600 in), in px. */
const BORDER_DPI = 600;
const UNIT_PX = PIXELS_PER_INCH / BORDER_DPI;

/**
 * Band and gap widths of the compound line styles, from the top (left) edge of the border to its
 * inner side, alternating band and gap, in px. The same order is drawn for all four sides: Word
 * does not mirror a bottom or right border. Measured on paragraph and cell edges in Word's
 * PDF export at `w:sz` 1 to 96 (#388).
 *
 * - `w` = whole printer dots after truncating the authored width to whole twips.
 * - `double` and `triple`: bands and gaps of `w`.
 * - small gap: a 0.72 pt thin band and gap, one `w` band.
 * - medium gap: the thin band and gap use half the twip width, floored to a printer dot.
 * - large gap: a 1.44 pt band, a 0.72 pt thin band, and a gap of `w`.
 * - the thin-thick styles put the `w`-wide (or 1.44 pt) band first, the thick-thin styles last.
 */
export function compoundBorder(
	style: string | undefined,
	sizeEighthPoints: number,
): number[] | undefined {
	const steps = (count: number) => Math.max(1, Math.floor(count)) * UNIT_PX;
	// At sz 3, for example, 7.5 twips becomes 7, which fits two dots.
	const twips = Math.floor((sizeEighthPoints * TWIPS_PER_POINT) / 8);
	const dots = (twips * BORDER_DPI) / TWIPS_PER_INCH;
	const w = steps(dots);
	if (style === 'triple') return [w, w, w, w, w];
	if (style === 'double') return [w, w, w];
	const match = /^(thinThickThin|thinThick|thickThin)(Small|Medium|Large)Gap$/.exec(style ?? '');
	if (!match) return undefined;
	const small = steps(6);
	const half = steps(dots / 2);
	const [big, thin, gap] =
		match[2] === 'Small'
			? [w, small, small]
			: match[2] === 'Medium'
				? [w, half, half]
				: [steps(12), small, w];
	// Word's "thin thick" lists the wide band first; "thick thin" lists it last.
	if (match[1] === 'thinThickThin') {
		const outer = match[2] === 'Medium' ? half : thin;
		return [outer, gap, match[2] === 'Large' ? steps(12) : big, gap, outer];
	}
	return match[1] === 'thinThick' ? [big, gap, thin] : [thin, gap, big];
}

/** Bands of a compound border, measured from its top (left) edge, in the order Word draws them. */
export function paragraphBorderBands(line: Pick<LayoutParagraphBorder, 'compound'>) {
	let offsetPx = 0;
	const bands: { offsetPx: number; widthPx: number }[] = [];
	line.compound?.forEach((widthPx, index) => {
		if (index % 2 === 0) bands.push({ offsetPx, widthPx });
		offsetPx += widthPx;
	});
	return bands;
}

/** The border includes a first line that hangs outside the body text. */
export function paragraphBorderIndents(paragraph: LayoutParagraph) {
	const { leftPx, rightPx, firstLineExtraPx } = resolveIndents(paragraph);
	const hanging = Math.min(0, firstLineExtraPx);
	return paragraph.direction === 'rtl'
		? { leftPx, rightPx: rightPx + hanging }
		: { leftPx: leftPx + hanging, rightPx };
}

/** Word draws both ends of a paragraph border about 1.4 pt beyond its text box (#641). */
export const PARAGRAPH_BORDER_SIDE_INSET_PX = pointsToPx(1.44);

/** Paragraph borders and shading from resolved formatting. */
export function paragraphBox(
	formatting: ParagraphFormatting,
	theme: DocumentModel['theme'],
): Pick<LayoutParagraph, 'borders' | 'shading'> & {
	betweenBorder?: LayoutParagraphBorders['top'];
} {
	const borders: LayoutParagraphBorders = {};
	let betweenBorder: LayoutParagraphBorders['top'];
	for (const side of ['top', 'bottom', 'left', 'right', 'between'] as const) {
		const source = formatting.borders?.[side];
		const line = border(source, theme, true);
		if (!line) continue;
		const compound = compoundBorder(source?.style, source?.sizeEighthPoints ?? 4);
		const resolved = {
			...line,
			spacePx: pointsToPx(source?.spacePoints ?? 0),
			...(compound ? { compound, widthPx: compound.reduce((sum, width) => sum + width, 0) } : {}),
		};
		if (side === 'between') betweenBorder = resolved;
		else borders[side] = resolved;
	}
	const fill =
		(formatting.shadingThemeFill && theme
			? resolveThemeColorReference(formatting.shadingThemeFill, theme)
			: undefined) ?? formatting.shadingFill;
	const shading = cssHex(percentageShadingColor(fill, formatting.percentageShading));
	return {
		...(Object.keys(borders).length ? { borders } : {}),
		...(shading ? { shading } : {}),
		...(betweenBorder ? { betweenBorder } : {}),
	};
}

/**
 * Word draws consecutive paragraphs with identical borders as one box: the top line only above
 * the first, the bottom line only below the last, and the `between` line (if any) between them.
 */
export function groupParagraphBorders(
	blocks: LayoutBlock[],
	between: Map<LayoutParagraph, LayoutParagraphBorders['top']>,
	dropped?: ReadonlySet<LayoutBlock>,
): void {
	// Keys come from the original borders, before any paragraph in the group is adjusted. A
	// paragraph with only a `between` line is grouped too (#417).
	const keys = blocks.map((block) => {
		if (block.kind !== 'paragraph' || dropped?.has(block)) return undefined;
		const line = between.get(block);
		if (!block.borders && !line) return undefined;
		// Compare the drawn edges, in whole twips, including any hanging first line (#584, #652).
		const { leftPx, rightPx } = paragraphBorderIndents(block);
		return JSON.stringify([
			block.borders ?? {},
			line ?? null,
			pxToTwips(leftPx),
			pxToTwips(rightPx),
			block.textFrame ?? null,
		]);
	});
	const joins = paragraphBorderJoins(keys);
	blocks.forEach((block, index) => {
		const join = joins[index];
		if (block.kind !== 'paragraph' || !join || (!join.joinPrevious && !join.joinNext)) return;
		const nextBlock: LayoutParagraph = { ...block };
		const line = between.get(block);
		const borders = groupedBorderSides(block.borders, line, join);
		if (join.joinNext) {
			nextBlock.borderJoinNext = true;
			// Word leaves the `w:space` of the between line under this paragraph; the line and its
			// second gap open the next one, so only the first gap counts at a page's end.
			if (line) nextBlock.borderGapBelowPx = line.spacePx;
		}
		if (Object.keys(borders).length) nextBlock.borders = borders;
		else delete nextBlock.borders;
		blocks[index] = nextBlock;
	});
}
