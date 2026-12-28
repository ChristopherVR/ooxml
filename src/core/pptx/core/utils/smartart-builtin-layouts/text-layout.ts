/**
 * Home > Convert to SmartArt: the paragraphs of a text box become the nodes of a new diagram in
 * one of PowerPoint's built-in layouts. A paragraph indented under another becomes its child, so
 * bullet levels turn into diagram levels; blank paragraphs are left out. The words keep
 * their own bold, colour and the like (`text-runs.ts`); the rest is the diagram's own style.
 *
 * The layouts come from the built-in definitions, so this module belongs to the lazy
 * `ooxml-core/pptx/smartart-layouts` entry.
 *
 * @module utils/smartart-builtin-layouts/text-layout
 */
import type { PptxSmartArtData, PptxSmartArtNode } from '../../types';
import { applyBuiltinSmartArtLayout, findBuiltinSmartArtLayout } from './index';
import { textSmartArtNodeText, type TextSmartArtRun } from './text-runs';

/** Most paragraphs one conversion takes; the layout engine's work grows with the node count. */
export const MAX_TEXT_SMARTART_NODES = 300;

/** A paragraph of the converted text: its plain text and `a:pPr/@lvl` (0 is the top level). */
export interface TextSmartArtParagraph {
	text: string;
	level: number;
	/** The same text in pieces with their looks; without it the node's text is plain. */
	runs?: readonly TextSmartArtRun[] | undefined;
}

/** Diagram nodes for `paragraphs`, in order; `idPrefix` keeps their ids unique in the deck. */
export function textSmartArtNodes(
	paragraphs: readonly TextSmartArtParagraph[],
	idPrefix: string,
): PptxSmartArtNode[] {
	const nodes: PptxSmartArtNode[] = [];
	// The open ancestors of the next paragraph, shallowest first. A skipped level (0 then 2)
	// still nests one step only, and a list that starts indented starts at the top level.
	const open: Array<{ level: number; id: string }> = [];
	for (const paragraph of paragraphs) {
		const content = textSmartArtNodeText(paragraph.text, paragraph.runs);
		if (!content.text) continue;
		const level = Math.max(0, paragraph.level);
		while (open.length > 0 && open[open.length - 1]!.level >= level) open.pop();
		const id = `${idPrefix}-node-${nodes.length + 1}`;
		const parent = open[open.length - 1];
		nodes.push({ id, ...content, ...(parent && { parentId: parent.id }) });
		open.push({ level, id });
	}
	return nodes;
}

/**
 * The SmartArt data of `paragraphs` in the built-in layout `layoutId`, or `undefined` when there
 * is no text, too much of it, or no such layout. The drawing is left for the caller to build.
 */
export function textSmartArtData(
	paragraphs: readonly TextSmartArtParagraph[],
	layoutId: string,
	idPrefix: string,
): PptxSmartArtData | undefined {
	const nodes = textSmartArtNodes(paragraphs, idPrefix);
	if (nodes.length === 0 || nodes.length > MAX_TEXT_SMARTART_NODES) return undefined;
	if (!findBuiltinSmartArtLayout(layoutId)) return undefined;
	const data = applyBuiltinSmartArtLayout(
		{ colorScheme: 'monochromatic1', style: 'flat', nodes },
		layoutId,
	);
	const sourceText = nodes.map(({ id, text }) => ({ id, text }));
	return { ...data, sourceText, drawingShapes: [] };
}
