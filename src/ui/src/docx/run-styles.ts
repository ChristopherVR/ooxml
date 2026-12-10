import { onFontSetChange } from '../fonts/font-set-events';
import { Plugin, PluginKey, type EditorState } from 'prosemirror-state';
import { Decoration } from 'prosemirror-view';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import {
	isValidLanguageTag,
	resolveRunFormatting,
	reviewRunFormatting,
	type DocumentModel,
	type RunFormatting,
	type TextRun,
} from 'ooxml-core/docx';
import { appendInlineNode } from './run-adapter';
import { smallCapsRuns } from 'ooxml-core/docx/ui';
import { runFontSizePt } from 'ooxml-core/docx/layout';
import { smallCapsPieceCss } from './small-caps-dom';
import { segmentByScript } from 'ooxml-core/text';
import { scaledSegments, scaleMeasurer } from './run-scale';
import { scaledParagraphBreaks } from './scaled-paragraph-breaks';
import type { ReviewDisplayMode } from './review-display';
import { displayParagraph } from './review-paragraph-display';
import { reviewRunCss } from './review-run-css';
import { DecorationCache } from './decoration-cache';
import { ParagraphDecorationCache, ParagraphDecorationBuilder } from './paragraph-decoration-cache';
import { tableStyleAt, visitStyledParagraphs } from './styled-paragraphs';
import { blockRangeEdit, incrementalBlockLimit, textblockEdit } from './textblock-edit';
import { createDecorationSet } from './decoration-tree';
import { decorationsWithin } from './decoration-ranges';
import { runFormattingCss, themeFontOf } from './run-formatting-css';

export { runFormattingCss, themeFontOf } from './run-formatting-css';

/** The run an inline node stands for, with its marks or attributes as direct formatting. */
export function runOf(node: ProseMirrorNode): TextRun | undefined {
	const runs: TextRun[] = [];
	appendInlineNode(runs, node);
	return runs[0];
}

/** Keep adjacent text with the same size together, even when its scripts differ. */
function sizedText(text: string, resolved: RunFormatting) {
	const complexSize = resolved.fontSizeComplexScript;
	if (complexSize === undefined || complexSize === resolved.fontSize)
		return [{ text, startIndex: 0, formatting: resolved }];
	const complex = { ...resolved, fontSize: complexSize };
	const pieces: { text: string; startIndex: number; formatting: RunFormatting }[] = [];
	for (const { text: part, startIndex, script } of segmentByScript(text)) {
		const formatting = script === 'complexScript' ? complex : resolved;
		const previous = pieces.at(-1);
		if (previous?.formatting === formatting) previous.text += part;
		else pieces.push({ text: part, startIndex, formatting });
	}
	return pieces;
}

/**
 * Renders formatting a run inherits from document defaults, its paragraph style, its table's style
 * (e.g. a bold header row), its character style and the theme. It is display-only: decorations
 * never enter the model or collaboration steps.
 */
export const runStylesKey = new PluginKey('dve-run-styles');

/** The document model the editor's run-style decorations resolve against, if the plugin is on. */
export function styleModelOf(state: EditorState): DocumentModel | undefined {
	return (
		runStylesKey.get(state)?.spec as { getModel?: () => DocumentModel } | undefined
	)?.getModel?.();
}

export function runStylesPlugin(
	getModel: () => DocumentModel,
	getMode: () => ReviewDisplayMode = () => 'all',
) {
	let measurer = scaleMeasurer();
	const cache = new DecorationCache();
	const paragraphs = new ParagraphDecorationCache();
	return new Plugin({
		key: runStylesKey,
		getModel,
		view(view) {
			const fonts = view.dom.ownerDocument.fonts;
			const refresh = () => {
				measurer = scaleMeasurer();
				cache.clear();
				view.dispatch(view.state.tr.setMeta('addToHistory', false).setMeta(runStylesKey, 'fonts'));
			};
			// Late webfonts and host fonts (`fonts`, which fire no `loadingdone`) alike.
			return { destroy: onFontSetChange(fonts, refresh) };
		},
		props: {
			decorations(state) {
				const model = getModel();
				const mode = getMode();
				const inputs = [
					model.characterStyles,
					model.paragraphStyles,
					model.theme,
					model.fontFallbacks,
					model.tableStyles,
					model.overrideTableStyleFontSizeAndJustification,
					model.latentStyles,
					model.usesImplicitNormalStyle,
					mode,
				];
				const cached = cache.get(state.doc, inputs);
				if (cached) return cached;
				const visitParagraph = (
					decorations: Decoration[],
					paragraph: ProseMirrorNode,
					position: number,
					tableStyleRun?: RunFormatting,
				) => {
					const inputs = [
						model.characterStyles,
						model.paragraphStyles,
						model.theme,
						model.fontFallbacks,
						model.overrideTableStyleFontSizeAndJustification,
						mode,
						measurer,
						JSON.stringify(tableStyleRun),
					];
					const cached = paragraphs.get(paragraph, inputs);
					if (cached) {
						decorations.push(...paragraphs.place(cached, position));
						if (cached.hasScale) decorations.push(...scaledParagraphBreaks(paragraph, position));
						return;
					}
					const start = 1;
					const localDecorations: Decoration[] = [];
					const builder = new ParagraphDecorationBuilder();
					const paragraphStyleId = displayParagraph(paragraph, mode).value.style;
					let hasScale = false;
					paragraph.forEach((child, offset) => {
						if (!child.isInline || child.type.name === 'equation') return;
						const current = runOf(child);
						if (!current) return;
						const projected = reviewRunFormatting(current, mode);
						const run = projected.value;
						const resolved = resolveRunFormatting(run, {
							runCatalog: model.characterStyles,
							paragraphCatalog: model.paragraphStyles,
							paragraphStyleId,
							...(tableStyleRun ? { tableStyleRun } : {}),
							overrideTableStyleFontSizeAndJustification:
								model.overrideTableStyleFontSizeAndJustification,
						});
						const originalAttrs =
							mode === 'original'
								? {
										...(run.language && isValidLanguageTag(run.language)
											? { lang: run.language }
											: {}),
										...(run.rtl !== undefined ? { dir: run.rtl ? 'rtl' : 'ltr' } : {}),
										...(projected.error ? { 'data-review-format-error': projected.error } : {}),
									}
								: {};
						const hidden = resolved.vanish === true;
						if (!child.isText) {
							localDecorations.push(
								builder.node(start + offset, start + offset + child.nodeSize, {
									style: `${runFormattingCss(resolved, model.theme, undefined, model.fontFallbacks)};${reviewRunCss(resolved)}`,
									...(run.language && isValidLanguageTag(run.language)
										? { lang: run.language }
										: {}),
									...(run.rtl !== undefined ? { dir: run.rtl ? 'rtl' : 'ltr' } : {}),
									...(projected.error ? { 'data-review-format-error': projected.error } : {}),
									...(hidden ? { class: 'dve-hidden-text' } : {}),
								}),
							);
							return;
						}
						for (const { text, startIndex, formatting } of sizedText(child.text ?? '', resolved)) {
							const script =
								formatting.verticalAlign === 'superscript' ||
								formatting.verticalAlign === 'subscript';
							const style =
								mode === 'original'
									? `${runFormattingCss(formatting, model.theme, undefined, model.fontFallbacks)};${reviewRunCss(formatting)}`
									: runFormattingCss(formatting, model.theme, run, model.fontFallbacks);
							const from = start + offset + startIndex;
							const segments = scaledSegments(
								text,
								formatting,
								themeFontOf(formatting, model.theme) ?? formatting.fontFamily,
								measurer,
							);
							if (segments.length) {
								hasScale = true;
								for (const segment of segments)
									localDecorations.push(
										builder.inline(
											from + segment.from,
											from + segment.to,
											{
												style: `${style};${segment.css}`,
												...originalAttrs,
												class: `dve-scaled-text${hidden ? ' dve-hidden-text' : ''}`,
											},
											{ segment: startIndex + segment.from },
										),
									);
							} else if (style || hidden) {
								localDecorations.push(
									builder.inline(from, from + text.length, {
										...originalAttrs,
										...(style ? { style } : {}),
										...(hidden ? { class: 'dve-hidden-text' } : {}),
									}),
								);
							}
							// Lowercase letters of a small-caps run are capitals at 0.8 of its size, as in Word.
							if (formatting.smallCaps && !formatting.caps)
								for (const part of smallCapsRuns(text, 0))
									if (part.small)
										localDecorations.push(
											builder.inline(from + part.from, from + part.to, {
												class: 'dve-small-caps',
												style: smallCapsPieceCss(
													formatting.fontSize === undefined
														? undefined
														: runFontSizePt(formatting.fontSize, script),
												),
											}),
										);
						}
					});
					if (hasScale) decorations.push(...scaledParagraphBreaks(paragraph, position));
					const value = paragraphs.set(paragraph, inputs, builder, hasScale);
					decorations.push(...paragraphs.place(value, position));
				};
				// An edit inside one paragraph redraws only that paragraph's runs.
				const previous = cache.previous(inputs);
				const edit = previous && textblockEdit(previous.doc, state.doc);
				if (edit && edit.after.type.name === 'paragraph') {
					const fresh: Decoration[] = [];
					visitParagraph(
						fresh,
						edit.after,
						edit.pos + 1,
						tableStyleAt(state.doc, edit.pos + 1, model)?.run,
					);
					const stale = decorationsWithin(
						previous.value,
						edit.pos,
						edit.pos + edit.before.nodeSize,
					);
					return cache.set(
						state.doc,
						inputs,
						previous.value.remove(stale).map(edit.map, state.doc).add(state.doc, fresh),
					);
				}
				// A split, join or paste redraws only the top-level blocks it replaced: a run's display
				// depends on its paragraph and, in a table, on its cell's place in that table.
				const range =
					previous && blockRangeEdit(previous.doc, state.doc, incrementalBlockLimit(state.doc));
				if (range) {
					const fresh: Decoration[] = [];
					visitStyledParagraphs(
						state.doc,
						model,
						(node, pos, tableStyle) => visitParagraph(fresh, node, pos + 1, tableStyle?.run),
						range.fromIndex,
						range.toIndexAfter,
					);
					const stale = decorationsWithin(previous.value, range.from, range.toBefore);
					return cache.set(
						state.doc,
						inputs,
						previous.value.remove(stale).map(range.map, state.doc).add(state.doc, fresh),
					);
				}
				const decorations: Decoration[] = [];
				visitStyledParagraphs(state.doc, model, (node, pos, tableStyle) =>
					visitParagraph(decorations, node, pos + 1, tableStyle?.run),
				);
				return cache.set(state.doc, inputs, createDecorationSet(state.doc, decorations));
			},
		},
	});
}
