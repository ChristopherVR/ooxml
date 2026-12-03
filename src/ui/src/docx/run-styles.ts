import { onFontSetChange } from '../fonts/font-set-events';
import { Plugin, PluginKey, type EditorState } from 'prosemirror-state';
import { Decoration, DecorationSet } from 'prosemirror-view';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import {
	resolveRunFormatting,
	resolveThemeColorReference,
	reviewRunFormatting,
	themeRunFont,
	type DocumentModel,
	type RunFormatting,
	type TextRun,
} from 'ooxml-core/docx';
import { appendInlineNode } from './run-adapter';
import { ligatureStyle, smallCapsRuns } from 'ooxml-core/docx/ui';
import { cssFontStack, runFontSizePt } from 'ooxml-core/docx/layout';
import { smallCapsPieceCss } from './small-caps-dom';
import { segmentByScript } from 'ooxml-core/text';
import { scaledSegments, scaleMeasurer } from './run-scale';
import { scaledParagraphBreaks } from './scaled-paragraph-breaks';
import type { ReviewDisplayMode } from './review-display';
import { displayParagraph } from './review-paragraph-display';
import { reviewRunCss } from './review-run-css';
import { DecorationCache } from './decoration-cache';
import { ParagraphDecorationCache, ParagraphDecorationBuilder } from './paragraph-decoration-cache';
import { visitStyledParagraphs } from './styled-paragraphs';

type Theme = NonNullable<DocumentModel['theme']>;

export function themeFontOf(
	formatting: RunFormatting,
	theme: Theme | undefined,
): string | undefined {
	const role = formatting.fontTheme?.ascii ?? formatting.fontTheme?.hAnsi;
	return theme ? themeRunFont(theme, role, 'ascii') : undefined;
}

const safeColor = (value: string | undefined) =>
	value && /^#[0-9a-f]{6}$/i.test(value) ? value : undefined;

/** CSS for inherited run formatting; direct formatting still renders through the run's own marks. */
export function runFormattingCss(
	formatting: RunFormatting,
	theme?: Theme,
	direct: RunFormatting = {},
	fontFallbacks?: DocumentModel['fontFallbacks'],
): string {
	const css: string[] = [];
	const script =
		formatting.verticalAlign === 'superscript' || formatting.verticalAlign === 'subscript';
	if (formatting.ligatures) css.push(ligatureStyle(formatting.ligatures));
	// Word toggle properties cancel out when set at an odd number of levels; a direct toggle that the
	// hierarchy cancels still renders its mark, so the decoration (inside the mark) resets it.
	if (formatting.bold) css.push('font-weight:700');
	else if (direct.bold) css.push('font-weight:400');
	if (formatting.italic) css.push('font-style:italic');
	else if (direct.italic) css.push('font-style:normal');
	const lines = [
		formatting.underline ? 'underline' : '',
		formatting.strike || formatting.doubleStrike ? 'line-through' : '',
	].filter(Boolean);
	if (lines.length) css.push(`text-decoration-line:${lines.join(' ')}`);
	if (formatting.caps) css.push('text-transform:uppercase');
	else if (direct.caps) css.push('text-transform:none');
	// The longhand: the font-variant shorthand would turn the run's ligatures back on (#444).
	if (formatting.smallCaps) css.push('font-variant-caps:small-caps');
	else if (direct.smallCaps) css.push('font-variant-caps:normal');
	if (formatting.fontSize) css.push(`font-size:${runFontSizePt(formatting.fontSize, script)}pt`);
	if (formatting.verticalAlign && direct.verticalAlign === undefined)
		css.push(
			`vertical-align:${formatting.verticalAlign === 'baseline' ? 'baseline' : formatting.verticalAlign === 'superscript' ? 'super' : 'sub'}`,
		);
	const family = themeFontOf(formatting, theme) ?? formatting.fontFamily;
	// The metric-compatible stack Print Layout measures with (Calibri, then Carlito), so a loaded
	// clone paints here too and Web Layout breaks lines like the pages.
	if (family)
		css.push(`font-family:${cssFontStack(family, fontFallbacks?.get(family.toLowerCase()))}`);
	const color =
		(formatting.colorTheme && theme
			? safeColor(resolveThemeColorReference(formatting.colorTheme, theme))
			: undefined) ?? safeColor(formatting.color);
	if (color) css.push(`color:${color}`);
	if (formatting.characterSpacingTwips !== undefined)
		css.push(`letter-spacing:${formatting.characterSpacingTwips / 20}pt`);
	// Direct position lives on its mark, including in read-only previews. Applying it to an inner
	// decoration too would move the baseline twice.
	if (formatting.positionHalfPoints !== undefined && direct.positionHalfPoints === undefined) {
		if (script && direct.verticalAlign === undefined)
			css.push('position:relative', `top:${-formatting.positionHalfPoints / 2}pt`);
		else css.push(`vertical-align:${formatting.positionHalfPoints / 2}pt`);
	}
	if (formatting.kerningHalfPoints !== undefined) {
		const threshold = formatting.kerningHalfPoints / 2;
		css.push(
			`font-kerning:${threshold > 0 && (formatting.fontSize ?? 11) >= threshold ? 'normal' : 'none'}`,
		);
	}
	return css.join(';');
}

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
				const decorations: Decoration[] = [];
				const visitParagraph = (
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
										...(run.language ? { lang: run.language } : {}),
										...(run.rtl !== undefined ? { dir: run.rtl ? 'rtl' : 'ltr' } : {}),
										...(projected.error ? { 'data-review-format-error': projected.error } : {}),
									}
								: {};
						const hidden = resolved.vanish === true;
						if (!child.isText) {
							localDecorations.push(
								builder.node(start + offset, start + offset + child.nodeSize, {
									style: `${runFormattingCss(resolved, model.theme, undefined, model.fontFallbacks)};${reviewRunCss(resolved)}`,
									...(run.language ? { lang: run.language } : {}),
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
				visitStyledParagraphs(state.doc, model, (node, pos, tableStyle) =>
					visitParagraph(node, pos + 1, tableStyle?.run),
				);
				return cache.set(state.doc, inputs, DecorationSet.create(state.doc, decorations));
			},
		},
	});
}
