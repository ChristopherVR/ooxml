import { documentParagraphs } from '../cell-blocks';
import type { Block, DocumentModel, TextBoxContent } from '../model';
import type { SectionDocumentGrid } from '../section-model';

/** Section grids for text boxes anchored in body paragraphs and table cells. */
export function textBoxGrids(
	model: DocumentModel,
	story: readonly Block[],
): ReadonlyMap<TextBoxContent, SectionDocumentGrid> {
	const grids = new Map<TextBoxContent, SectionDocumentGrid>();
	const sections = model.sections;
	if (
		story !== model.blocks ||
		!sections?.some(
			({ documentGrid }) =>
				documentGrid?.type === 'lines' || documentGrid?.type === 'linesAndChars',
		)
	)
		return grids;
	const blockPositions = new Map(story.map(({ id }, index) => [id, index]));
	let start = 0;
	for (const [index, section] of sections.entries()) {
		const end =
			index === sections.length - 1
				? story.length
				: (blockPositions.get(section.endsAtBlockId) ?? start - 1) + 1;
		const grid = section.documentGrid;
		if (grid?.type === 'lines' || grid?.type === 'linesAndChars') {
			for (const paragraph of documentParagraphs(story.slice(start, end))) {
				for (const { image } of paragraph.runs) {
					if (image?.textBoxContent) grids.set(image.textBoxContent, grid);
				}
			}
		}
		start = Math.max(start, end);
	}
	return grids;
}
