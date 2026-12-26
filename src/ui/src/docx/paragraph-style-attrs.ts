import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { Decoration } from 'prosemirror-view';
import {
	contextualSpacingTwips,
	displayListLabel,
	type DocumentModel,
	type ParagraphFormatting,
	type ParagraphListLabel,
} from 'ooxml-core/docx';
import {
	paragraphBoxGroups,
	withParagraphThemeColors,
	type ParagraphBoxGroupView,
} from 'ooxml-core/docx/ui';
import { paragraphStyle } from './schema';
import { lineLiftCss } from './line-lift';
import { listMarkerDisplay } from './list-marker-display';
import type { scaleMeasurer } from './run-scale';
import type { ReviewDisplayMode } from './review-display';
import { type displayParagraph, ORIGINAL_PARAGRAPH_RESET } from './review-paragraph-display';

/** The attributes of a paragraph's node decoration. */
export type ParagraphAttrs = Parameters<typeof Decoration.node>[2];

/** What one pass knows about a paragraph. Entries belong to one pass and change with it. */
export interface Entry {
	node: ProseMirrorNode;
	pos: number;
	readonly tableParagraph: ParagraphFormatting | undefined;
	readonly effective: ParagraphFormatting;
	/** `lineLiftPx` of its present content. */
	readonly lift: number;
	readonly styleId: string | undefined;
	label: ParagraphListLabel | undefined;
	rendered: ParagraphAttrs | undefined;
}

export interface PassInputs {
	readonly model: DocumentModel;
	readonly mode: ReviewDisplayMode;
	/** Ids of the paragraphs that end a section, the body's last section excepted. */
	readonly sectionBreaks: ReadonlySet<string | undefined>;
	readonly measurer: ReturnType<typeof scaleMeasurer>;
	readonly pictureUrl: ((partName: string, contentType: string) => string | undefined) | undefined;
}

/**
 * A paragraph's display reads the entries from one before to two after it (`render`: its
 * contextual spacing the adjacent ones, its border group the keys beside it and the next one's
 * spacing), so a change to one entry reaches two before it and one after.
 */
export const REACH_BEFORE = 2;
export const REACH_AFTER = 1;

/** The first entry at or after `pos`. */
export function firstFrom(entries: readonly Entry[], pos: number): number {
	let low = 0;
	let high = entries.length;
	while (low < high) {
		const middle = (low + high) >> 1;
		if (entries[middle]!.pos < pos) low = middle + 1;
		else high = middle;
	}
	return low;
}

/**
 * The spacing, border box and lift of entries `from` to `to` that their neighbours decide: contextual
 * spacing compares a paragraph with its adjacent siblings, and a border group's box with the
 * paragraphs on both sides and the spacing of the next.
 */
export function neighbourDisplay(entries: readonly Entry[], from: number, to: number) {
	const start = Math.max(0, from - REACH_BEFORE);
	const end = Math.min(entries.length, to + REACH_AFTER);
	const slice = entries.slice(start, end);
	const adjacent = (index: number) => {
		const entry = entries[index];
		const next = entries[index + 1];
		return Boolean(entry && next && entry.pos + entry.node.nodeSize === next.pos);
	};
	const spaced = (index: number) => {
		const entry = entries[index];
		return entry && { ...entry.effective, styleId: entry.styleId };
	};
	const contextuals = slice.map(({ effective, styleId }, offset) => {
		const index = start + offset;
		return contextualSpacingTwips(
			adjacent(index - 1) ? spaced(index - 1) : undefined,
			{ ...effective, styleId },
			adjacent(index) ? spaced(index + 1) : undefined,
		);
	});
	const groups = paragraphBoxGroups(
		slice.map(({ effective, label }, offset) => ({
			formatting: effective,
			label,
			contextual: contextuals[offset]!,
			adjacentToNext: adjacent(start + offset),
		})),
	);
	return Array.from({ length: to - from }, (_, offset) => {
		const group = groups[from - start + offset];
		const index = from + offset;
		const lift = lineLiftCss(
			entries[index]!.lift,
			adjacent(index - 1) ? entries[index - 1]!.lift : 0,
			adjacent(index) ? entries[index + 1]!.lift : 0,
		);
		return {
			contextual: { ...contextuals[from - start + offset], ...group?.spacing },
			group,
			lift,
		};
	});
}

export interface ParagraphDisplay {
	readonly effective: ParagraphFormatting;
	readonly label: ParagraphListLabel | undefined;
	/** Spacing after contextual spacing and border groups. */
	readonly contextual: { beforeTwips?: number | undefined; afterTwips?: number | undefined };
	readonly box: ParagraphBoxGroupView['box'] | undefined;
	/** Where the extra space of its line spacing goes (`lineLiftCss`). */
	readonly lift: string;
	readonly model: DocumentModel;
	readonly mode: ReviewDisplayMode;
	readonly measurer: ReturnType<typeof scaleMeasurer>;
	readonly pictureUrl: ((partName: string, contentType: string) => string | undefined) | undefined;
}

/** How the editor draws a paragraph: its formatting as CSS, its list marker and direction. */
export function paragraphDecorationAttrs(
	node: ProseMirrorNode,
	projected: ReturnType<typeof displayParagraph>,
	display: ParagraphDisplay,
): ParagraphAttrs {
	const { effective, label, contextual, box, model, mode } = display;
	const paragraph = projected.value;
	const reset =
		mode === 'original' && node.attrs.formatRevision && !projected.error
			? `${ORIGINAL_PARAGRAPH_RESET};`
			: '';
	const marker = listMarkerDisplay(
		node,
		{ ...paragraph, ...effective },
		label,
		model,
		display.measurer,
		display.pictureUrl,
	);
	const list = label
		? {
				listIndentLeftTwips: label.indentLeftTwips ?? null,
				listHangingTwips: label.hangingTwips ?? null,
				listFirstLineTwips: label.firstLineTwips ?? null,
			}
		: { listIndentLeftTwips: null, listHangingTwips: null, listFirstLineTwips: null };
	const spacing = {
		...(contextual.beforeTwips !== undefined ? { spacingBeforeTwips: contextual.beforeTwips } : {}),
		...(contextual.afterTwips !== undefined ? { spacingAfterTwips: contextual.afterTwips } : {}),
	};
	return {
		style: `${reset}${paragraphStyle({
			...withParagraphThemeColors(effective, model.theme),
			...spacing,
			...list,
			...(box ? { borderGroup: box } : {}),
		})};${display.lift}${marker.css}`,
		...(projected.error ? { 'data-review-format-error': projected.error } : {}),
		...marker.attributes,
		...(label || node.attrs.listLabelText != null
			? {
					'data-list-label': label
						? `${displayListLabel(label.text, label.markerFormat?.fontFamily)}${label.suffix === 'space' ? ' ' : label.suffix === 'none' ? '' : '\t'}`
						: '',
				}
			: {}),
		...(effective.direction || reset ? { dir: effective.direction ?? 'ltr' } : {}),
	};
}
