import type { Node as ProseMirrorNode } from 'prosemirror-model';
import {
	computeListLabels,
	resolveParagraphNumbering,
	type Paragraph,
	type ParagraphListLabel,
	type TextRun,
} from 'ooxml-core/docx';
import { appendInlineNode } from './run-adapter';
import type { PassInputs } from './paragraph-style-attrs';

/**
 * The list labels of every paragraph of `doc`, counted as Word does in document order. A section
 * break's paragraph is counted with its runs (an empty one is skipped); `onSectionBreak` hears of
 * each, since its label then depends on its content.
 */
export function documentListLabels(
	doc: ProseMirrorNode,
	inputs: Pick<PassInputs, 'model' | 'sectionBreaks'>,
	project: (node: ProseMirrorNode) => Paragraph,
	onSectionBreak: (node: ProseMirrorNode) => void,
): Map<string, ParagraphListLabel> {
	const paragraphs: Paragraph[] = [];
	doc.descendants((node) => {
		if (node.type.name !== 'paragraph') return;
		const paragraph = project(node);
		if (!inputs.sectionBreaks.has(paragraph.id)) {
			paragraphs.push(paragraph);
			return;
		}
		onSectionBreak(node);
		if (!node.childCount) paragraphs.push(paragraph);
		else {
			const runs: TextRun[] = [];
			node.forEach((child) => appendInlineNode(runs, child));
			paragraphs.push({ ...paragraph, runs });
		}
	});
	return computeListLabels({ ...inputs.model, blocks: paragraphs });
}

/**
 * Whether adding or removing `node` can change a list label: it is numbered (directly or by its
 * style), shares an id with a labelled paragraph (labels are kept by id), shows a fixed label, or
 * ends a section. Any other paragraph leaves every list counter where it was.
 */
export function movesListCounter(
	node: ProseMirrorNode,
	paragraph: Paragraph,
	labels: ReadonlyMap<string, ParagraphListLabel>,
	inputs: Pick<PassInputs, 'model' | 'sectionBreaks'>,
): boolean {
	const catalog = inputs.model.numberingCatalog;
	return (
		labels.has(paragraph.id) ||
		inputs.sectionBreaks.has(paragraph.id) ||
		node.attrs.listLabelText != null ||
		Boolean(catalog && resolveParagraphNumbering(paragraph, inputs.model.paragraphStyles, catalog))
	);
}
