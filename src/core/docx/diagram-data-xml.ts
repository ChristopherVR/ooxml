// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The data part of an inserted SmartArt, written with the relationships of the part that holds it
// (`writeNewRelationships`), which loads this module only when a save has a new diagram.
import { createOfficeGuid } from '../crypto/uuid';
import { writeInsertedDiagramData } from '../diagram/write/inserted';
import type { DocxDiagram } from './diagram';

/** The data part of an inserted diagram (the shared `writeInsertedDiagramData`). */
export function insertedDiagramDataXml(
	diagram: DocxDiagram,
	createModelId: () => string = createOfficeGuid,
): string {
	return writeInsertedDiagramData(
		{
			nodes: diagram.nodes,
			layoutId: diagram.layout?.uniqueId ?? '',
			layoutCategory: diagram.layout?.family,
			quickStyleId: diagram.quickStyleId ?? '',
			colorsId: diagram.colorsId ?? '',
		},
		createModelId,
	);
}
