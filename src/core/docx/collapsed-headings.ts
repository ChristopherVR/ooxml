// Headings Word saved collapsed (`w15:collapsed`). Word's Collapsed Headings inspector reports any
// paragraph with the mark, a heading or not, whatever follows it (Word 16.0.20625).
import type { DocumentModel, Paragraph } from './model';
import { documentBlockLists, mapDocumentParagraphs } from './document-paragraphs';
import { forEachParagraph } from './parse-warnings';

/**
 * The ids of the paragraphs that are saved collapsed. `packageInformation.collapsedHeadings` says
 * so for a loaded document, whose paragraphs an editor rebuilds without the mark.
 */
export function collapsedHeadingIds(model: DocumentModel): string[] {
	const loaded = model.packageInformation?.collapsedHeadings;
	const known = loaded && new Set(loaded);
	const ids: string[] = [];
	for (const blocks of documentBlockLists(model))
		forEachParagraph(blocks, (paragraph) => {
			if (known ? known.has(paragraph.id) && paragraph.collapsed !== false : paragraph.collapsed)
				ids.push(paragraph.id);
		});
	return ids;
}

// `false`, not absent: the writer keeps the mark of a paragraph that says nothing about it.
const expand = (model: DocumentModel, ids: ReadonlySet<string>): DocumentModel =>
	mapDocumentParagraphs(model, (paragraph): Paragraph =>
		ids.has(paragraph.id) ? { ...paragraph, collapsed: false } : paragraph,
	);

/** Expands every collapsed heading, as Inspect Document's Collapsed Headings removal does. */
export function expandCollapsedHeadings(model: DocumentModel): DocumentModel {
	const ids = collapsedHeadingIds(model);
	if (!ids.length) return model;
	return {
		...expand(model, new Set(ids)),
		packageInformation: { ...model.packageInformation, collapsedHeadings: [] },
	};
}

/** The model a save writes: with every heading expanded, `base`'s paragraphs lose their marks. */
export function withExpandedHeadings(
	model: DocumentModel,
	base: DocumentModel | undefined,
): DocumentModel {
	const loaded = base?.packageInformation?.collapsedHeadings;
	if (!loaded?.length || model.packageInformation?.collapsedHeadings?.length !== 0) return model;
	return expand(model, new Set(loaded));
}
