import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import { resolvedAttrs } from './paragraph-format';
import { updateRuler, type RulerGeometry } from './ruler';
import { currentSectionIndex, sectionsOf } from './section-commands';
import { tableStyleAt } from './styled-paragraphs';

const px = (twips: unknown) =>
	typeof twips === 'number' && Number.isFinite(twips) ? twips / 15 : 0;

/** The ruler geometry for the paragraph holding the selection, from its section's page setup. */
export function rulerGeometry(view: EditorView, model: DocumentModel): RulerGeometry {
	const {
		doc,
		selection: { $from },
	} = view.state;
	const { attrs } = doc;
	const section = model.sections?.length
		? sectionsOf(model)[currentSectionIndex(view, model)]
		: undefined;
	const paragraph = resolvedAttrs(
		$from.parent.attrs,
		model,
		tableStyleAt(doc, $from.pos, model)?.paragraph,
	);
	const hanging = px(paragraph.hangingTwips);
	return {
		pageWidth: section ? px(section.pageWidthTwips) || 816 : Number(attrs.pageWidth) || 816,
		marginLeft: section ? px(section.margins?.leftTwips) : Number(attrs.marginLeft) || 0,
		marginRight: section ? px(section.margins?.rightTwips) : Number(attrs.marginRight) || 0,
		indentLeft: px(paragraph.indentStartTwips ?? paragraph.indentLeftTwips),
		indentRight: px(paragraph.indentEndTwips ?? paragraph.indentRightTwips),
		firstLine: hanging ? -hanging : px(paragraph.firstLineTwips),
	};
}

/** Widest page width across all sections of `model` (in CSS px at 100% zoom). */
function maxSectionWidth(model: DocumentModel, fallback: number): number {
	if (!model.sections?.length) return fallback;
	let widest = fallback;
	for (const section of model.sections) {
		const width = px(section.pageWidthTwips);
		if (width > widest) widest = width;
	}
	return widest;
}

/** Redraws the ruler, if the View tab has it on, for the current selection and zoom. */
export function syncRuler(toolbar: HTMLElement, view: EditorView, model: DocumentModel): void {
	const frame = toolbar.parentElement;
	const ruler = frame?.querySelector<HTMLElement>('.dve-ruler');
	if (!ruler) return;
	const paper = frame?.querySelector<HTMLElement>('.dve-paper');
	const zoom = Number(paper?.style.getPropertyValue('--dve-zoom')) || 1;
	const geometry = rulerGeometry(view, model);
	updateRuler(ruler, geometry, zoom);
	const canvas = ruler.parentElement;
	const inPrint = Boolean(canvas?.hasAttribute('data-print-view'));
	const widest = inPrint ? maxSectionWidth(model, geometry.pageWidth) : geometry.pageWidth;
	ruler.style.setProperty('--dve-ruler-width', `${geometry.pageWidth}px`);
	ruler.style.setProperty('--dve-max-page-width', `${widest}px`);
}
