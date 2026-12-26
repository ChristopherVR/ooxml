/**
 * Where multiple line spacing puts its extra space on the editing surface. CSS splits a line
 * height above and below the text; Word, and Print Layout after it, leave all of it below. The
 * paragraph is drawn higher by the upper half: its text, caret, selection and list number move
 * together, and no line changes its height.
 *
 * @module docx/line-lift
 */
import {
	resolveRunFormatting,
	type DocumentModel,
	type ParagraphFormatting,
} from 'ooxml-core/docx';
import { ptToPx } from 'ooxml-core/docx/layout';
import type { Node } from 'prosemirror-model';
import { runOf } from './run-styles';
import { NATURAL_LINE_HEIGHT } from './schema';

/** Inline nodes no taller than the text beside them. */
const TEXT_HIGH = new Set(['text', 'hardBreak', 'noteReference', 'fieldMarker', 'commentPoint']);

const SINGLE_TWIPS = 240;

/** The font size of the editing surface (`.dve-paper`), which every paragraph has. */
const PAPER_SIZE_PT = 11;

/** The lift of a paragraph with a drawing, an equation, ruby text or a page break: it stays. */
const TALL = -1;

/** The extra space above a line of a paragraph with multiple spacing, as a share of its text size. */
function upperShare(node: Node, formatting: ParagraphFormatting): number {
	const { lineSpacingTwips: line, lineSpacingRule: rule } = formatting;
	// A box (border, shading, content control) would move with the text it surrounds.
	return Number.isSafeInteger(line) &&
		Number(line) > SINGLE_TWIPS &&
		(rule == null || rule === 'auto') &&
		!formatting.borders &&
		!formatting.shadingFill &&
		!formatting.shadingThemeFill &&
		!formatting.percentageShading &&
		!node.attrs.dropCap &&
		!node.attrs.contentControl
		? ((Number(line) / SINGLE_TWIPS - 1) * NATURAL_LINE_HEIGHT) / 2
		: 0;
}

/**
 * How far a paragraph can be drawn higher, in pixels: the upper half of its smallest text's extra
 * space, which no line of it has less than. 0 without multiple spacing or with a box, negative
 * (`TALL`) when a line may be taller than its text and so have no space above it.
 */
export function lineLiftPx(
	node: Node,
	formatting: ParagraphFormatting,
	model: DocumentModel,
	paragraphStyleId: string | undefined,
): number {
	if (node.children.some((child) => !TEXT_HIGH.has(child.type.name))) return TALL;
	const share = upperShare(node, formatting);
	if (!share) return 0;
	let sizePt = Number.POSITIVE_INFINITY;
	for (const child of node.children) {
		const run = child.text?.trim() ? runOf(child) : undefined;
		if (!run) continue;
		const { fontSize, vanish } = resolveRunFormatting(run, {
			runCatalog: model.characterStyles,
			paragraphCatalog: model.paragraphStyles,
			paragraphStyleId,
		});
		if (!vanish) sizePt = Math.min(sizePt, fontSize ?? 0);
	}
	// The paragraph's own font holds up every line, smaller text included.
	const size = Math.max(PAPER_SIZE_PT, Number.isFinite(sizePt) ? sizePt : 0);
	return Math.round(share * ptToPx(size) * 100) / 100;
}

/**
 * The declarations of a paragraph from its lift and those of its neighbours. A paragraph drawn
 * higher than the one before it reaches over that one's last line with the empty top of its own
 * first line: the earlier one is stacked above it, so that a click and a selection there stay
 * its own. It cannot be when it holds a drawing, which may lie behind the text: then neither moves.
 */
export function lineLiftCss(lift: number, previous = 0, next = 0): string {
	const own = lift > 0 && previous !== TALL ? lift : 0;
	return `${own ? `inset-block-start:-${own}px;` : ''}${lift !== TALL && next > own ? 'z-index:1;' : ''}`;
}
