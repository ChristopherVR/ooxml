import { onFontSetChange } from '../fonts/font-set-events';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Plugin } from 'prosemirror-state';
import { Decoration } from 'prosemirror-view';
import {
	contextualSpacingTwips,
	contextualStyleId,
	resolveParagraphFormatting,
	computeListLabels,
	displayListLabel,
	type DocumentModel,
	type Paragraph,
	type ParagraphFormatting,
	type TextRun,
} from 'ooxml-core/docx';
import { paragraphBoxGroups } from 'ooxml-core/docx/ui';
import { paragraphStyle } from './schema';
import { listMarkerDisplay } from './list-marker-display';
import { scaleMeasurer } from './run-scale';
import type { ReviewDisplayMode } from './review-display';
import { displayParagraph, ORIGINAL_PARAGRAPH_RESET } from './review-paragraph-display';
import { AttributeCache, DecorationCache } from './decoration-cache';
import { visitStyledParagraphs } from './styled-paragraphs';
import { appendInlineNode } from './run-adapter';
import { textblockEdit } from './textblock-edit';
import { createDecorationSet, withChildLookup } from './decoration-tree';

/** Derived display formatting stays out of document attributes and collaboration steps. */
export function paragraphStylesPlugin(
	getModel: () => DocumentModel,
	getMode: () => ReviewDisplayMode = () => 'all',
	pictureUrl?: (partName: string, contentType: string) => string | undefined,
) {
	let measurer = scaleMeasurer();
	const cache = new DecorationCache();
	// Paragraphs whose display reads their content: a list label (its first run) or a section break.
	let contentSensitive = new WeakSet<ProseMirrorNode>();
	const projections = new AttributeCache<ReturnType<typeof displayParagraph>>();
	const attributes = new AttributeCache<Parameters<typeof Decoration.node>[2]>();
	const formatting = new AttributeCache<ReturnType<typeof resolveParagraphFormatting>>();
	const project = (node: Parameters<typeof displayParagraph>[0], mode: ReviewDisplayMode) =>
		projections.resolve(node.attrs, [mode], () => displayParagraph(node, mode));
	return new Plugin({
		view(view) {
			const reload = () => {
				measurer = scaleMeasurer();
				cache.clear();
				view.dispatch(
					view.state.tr.setMeta('list-marker-fonts', true).setMeta('addToHistory', false),
				);
			};
			// Host fonts (`fonts`) and late webfonts alike.
			const stop = onFontSetChange(document.fonts, reload);
			return { destroy: stop };
		},
		props: {
			decorations(state) {
				const model = getModel();
				const mode = getMode();
				// Sections matter only by where they break (labels and section-end paragraphs); the
				// model rebuilds its section list on every edit.
				const breaks = model.sections?.slice(0, -1).map((section) => section.endsAtBlockId);
				const inputs = [
					model.paragraphStyles,
					model.tableStyles,
					model.overrideTableStyleFontSizeAndJustification,
					model.numberingCatalog,
					model.theme,
					model.characterStyles,
					JSON.stringify(breaks),
					model.latentStyles,
					model.usesImplicitNormalStyle,
					model.doNotUseHtmlParagraphAutoSpacing,
					mode,
				];
				const cached = cache.get(state.doc, inputs);
				if (cached) return cached;
				// Text typed, deleted or pasted inside one paragraph changes no paragraph's display: the
				// decorations depend on attributes, neighbours and labels, which such an edit keeps.
				const previous = cache.previous(inputs);
				const edit = previous && textblockEdit(previous.doc, state.doc);
				if (edit && edit.before.type.name === 'paragraph' && !contentSensitive.has(edit.before))
					return cache.set(
						state.doc,
						inputs,
						withChildLookup(previous.value.map(edit.map, state.doc)),
					);
				contentSensitive = new WeakSet();
				const catalog = model.paragraphStyles;
				const paragraphs: Paragraph[] = [];
				const sectionBreaks = new Set(breaks);
				state.doc.descendants((node) => {
					if (node.type.name !== 'paragraph') return;
					const paragraph = project(node, mode).value;
					if (sectionBreaks.has(paragraph.id)) contentSensitive.add(node);
					if (sectionBreaks.has(paragraph.id) && node.childCount) {
						const runs: TextRun[] = [];
						node.forEach((child) => appendInlineNode(runs, child));
						paragraphs.push({ ...paragraph, runs });
					} else paragraphs.push(paragraph);
				});
				const labels = computeListLabels({ ...model, blocks: paragraphs });
				const decorations: Decoration[] = [];
				const styled: {
					node: ProseMirrorNode;
					pos: number;
					tableParagraph: ParagraphFormatting | undefined;
					effective: ParagraphFormatting;
					styleId: string | undefined;
				}[] = [];
				visitStyledParagraphs(state.doc, model, (node, pos, tableStyle) => {
					const tableParagraph = tableStyle?.paragraph;
					const effective = formatting.resolve(
						node.attrs,
						[
							catalog,
							JSON.stringify(tableParagraph),
							model.overrideTableStyleFontSizeAndJustification,
							mode,
						],
						() => {
							const paragraph = project(node, mode).value;
							return catalog || tableParagraph
								? resolveParagraphFormatting(
										paragraph,
										catalog,
										tableParagraph,
										model.overrideTableStyleFontSizeAndJustification,
									)
								: paragraph;
						},
					);
					const styleId = contextualStyleId(project(node, mode).value, catalog);
					styled.push({ node, pos, tableParagraph, effective, styleId });
				});
				const spaced = (index: number) => {
					const entry = styled[index];
					return entry && { ...entry.effective, styleId: entry.styleId };
				};
				// Contextual spacing and border groups compare a paragraph with its adjacent siblings.
				const adjacent = (index: number) => {
					const entry = styled[index];
					const next = styled[index + 1];
					return Boolean(entry && next && entry.pos + entry.node.nodeSize === next.pos);
				};
				const contextuals = styled.map(({ effective }, index) =>
					contextualSpacingTwips(
						adjacent(index - 1) ? spaced(index - 1) : undefined,
						{ ...effective, styleId: styled[index]?.styleId },
						adjacent(index) ? spaced(index + 1) : undefined,
					),
				);
				const groups = paragraphBoxGroups(
					styled.map(({ node, effective }, index) => ({
						formatting: effective,
						label: labels.get(String(node.attrs.id)),
						contextual: contextuals[index]!,
						adjacentToNext: adjacent(index),
					})),
				);
				styled.forEach(({ node, pos, tableParagraph, effective }, index) => {
					const group = groups[index];
					const contextual = { ...contextuals[index], ...group?.spacing };
					const label = labels.get(String(node.attrs.id));
					if (label || node.attrs.listLabelText != null) contentSensitive.add(node);
					const dependencies = [
						catalog,
						JSON.stringify(tableParagraph),
						model.overrideTableStyleFontSizeAndJustification,
						model.characterStyles,
						model.theme,
						mode,
						measurer,
						JSON.stringify(label),
						pictureUrl,
						label ? node.firstChild : undefined,
						contextual.beforeTwips,
						contextual.afterTwips,
						group && JSON.stringify(group.box),
					];
					const rendered = attributes.resolve(node.attrs, dependencies, () => {
						const projected = project(node, mode);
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
							measurer,
							pictureUrl,
						);
						const list = label
							? {
									listIndentLeftTwips: label.indentLeftTwips ?? null,
									listHangingTwips: label.hangingTwips ?? null,
									listFirstLineTwips: label.firstLineTwips ?? null,
								}
							: { listIndentLeftTwips: null, listHangingTwips: null, listFirstLineTwips: null };
						const spacing = {
							...(contextual.beforeTwips !== undefined
								? { spacingBeforeTwips: contextual.beforeTwips }
								: {}),
							...(contextual.afterTwips !== undefined
								? { spacingAfterTwips: contextual.afterTwips }
								: {}),
						};
						return {
							style: `${reset}${paragraphStyle({
								...effective,
								...spacing,
								...list,
								...(group ? { borderGroup: group.box } : {}),
							})};${marker.css}`,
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
					});
					decorations.push(Decoration.node(pos, pos + node.nodeSize, rendered));
				});
				return cache.set(
					state.doc,
					inputs,
					withChildLookup(createDecorationSet(state.doc, decorations)),
				);
			},
		},
	});
}

export { resetStylePicker, syncStylePicker } from './styles-group';
