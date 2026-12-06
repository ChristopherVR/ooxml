import { overridesTableStyleFontSizeAndJustification } from 'ooxml-core/docx';
import { onFontSetChange } from '../fonts/font-set-events';
import { Plugin } from 'prosemirror-state';
import { prepareListNumberFormats, type DocumentModel } from 'ooxml-core/docx';
import { scaleMeasurer } from './run-scale';
import type { ReviewDisplayMode } from './review-display';
import { DecorationCache } from './decoration-cache';
import { textblockEdit } from './textblock-edit';
import { ParagraphStyleRenderer } from './paragraph-style-pass';

/** Derived display formatting stays out of document attributes and collaboration steps. */
export function paragraphStylesPlugin(
	getModel: () => DocumentModel,
	getMode: () => ReviewDisplayMode = () => 'all',
	pictureUrl?: (partName: string, contentType: string) => string | undefined,
) {
	let measurer = scaleMeasurer();
	const cache = new DecorationCache();
	const renderer = new ParagraphStyleRenderer();
	return new Plugin({
		view(view) {
			const reload = () => {
				measurer = scaleMeasurer();
				cache.clear();
				renderer.clear();
				view.dispatch(
					view.state.tr.setMeta('list-marker-fonts', true).setMeta('addToHistory', false),
				);
			};
			// Host fonts (`fonts`) and late webfonts alike.
			const stop = onFontSetChange(document.fonts, reload);
			// A list defined in the editor, or a document not opened by `loadDocx`, may use a number
			// format that loads on demand (Hebrew, CJK, words...): draw its labels again once it has.
			let catalog: DocumentModel['numberingCatalog'];
			let destroyed = false;
			const prepare = () => {
				const next = getModel().numberingCatalog;
				if (next === catalog) return;
				catalog = next;
				prepareListNumberFormats(next)?.then(
					() => !destroyed && reload(),
					() => {},
				);
			};
			prepare();
			return {
				update: prepare,
				destroy: () => {
					destroyed = true;
					stop();
				},
			};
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
					overridesTableStyleFontSizeAndJustification(model),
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
				const pass = { model, mode, sectionBreaks: new Set(breaks), measurer, pictureUrl };
				const previous = cache.previous(inputs);
				// Text typed, deleted or pasted inside one paragraph changes no paragraph's display
				// unless the paragraph's content is shown (a list label, a section break); a split, join
				// or paste of paragraphs redraws the paragraphs it replaced and their neighbours.
				const edit = previous && textblockEdit(previous.doc, state.doc);
				const next =
					(previous && edit && renderer.typed(previous.doc, edit, state.doc)) ||
					(previous && renderer.update(previous.doc, state.doc, pass)) ||
					renderer.full(state.doc, pass);
				return cache.set(state.doc, inputs, next.set);
			},
		},
	});
}

export { resetStylePicker, syncStylePicker } from './styles-group';
