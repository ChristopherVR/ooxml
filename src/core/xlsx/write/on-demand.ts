// What only some workbooks need to be saved, in one chunk that `save.ts` loads for those: sheets
// that were copied, form controls without a drawing to keep, and what came from someone else in a
// shared workbook: shapes, and pictures of headers and footers.
import { NS, first, type XmlElement } from '../../xml/index';
import type { ShapeNode } from '../model-shapes';

export { projectCopiedDrawings } from './copied-drawings';
export { copyPrintParts } from './copied-print';
export { headerPicturesXml } from './header-pictures';
export { newButtonDrawing } from './form-buttons';

/** Names the picture of a shape's fill where its markup names none; `link` gives the id. */
export function linkFill(
	node: XmlElement,
	part: NonNullable<ShapeNode['fillPicture']>,
	link: (part: NonNullable<ShapeNode['fillPicture']>) => string,
): void {
	const properties = first(node, node.localName === 'grpSp' ? 'grpSpPr' : 'spPr', NS.xdr);
	const blip = first(first(properties, 'blipFill', NS.a), 'blip', NS.a);
	if (blip && !blip.hasAttributeNS(NS.r, 'embed')) blip.setAttributeNS(NS.r, 'r:embed', link(part));
}
