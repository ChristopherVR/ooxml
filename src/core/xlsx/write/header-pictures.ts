// The drawing of the header and footer pictures of a sheet that has none to keep: those that came
// from someone else in a shared workbook.
import { RELATIONSHIP_TYPES as REL } from '../../opc/relationship-types';
import { relativePartTarget } from '../../opc/clone-part-graph';
import { NS } from '../../xml/index';
import type { Worksheet } from '../model';
import { CONTENT_TYPES } from '../read/package';
import { RelationshipSet } from './package-writer';
import type { SaveContext } from './sheet-parts';
import { vmlAllocatorFor } from './vml-ids';
import { escapeAttr } from './xml-out';

const PICTURE_TYPE =
	'<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">' +
	'<v:stroke joinstyle="miter"/><v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/><v:f eqn="sum 0 0 @1"/>' +
	'<v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/>' +
	'<v:f eqn="prod @6 1 2"/><v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/><v:f eqn="prod @7 21600 pixelHeight"/>' +
	'<v:f eqn="sum @10 21600 0"/></v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>' +
	'<o:lock v:ext="edit" aspectratio="t"/></v:shapetype>';

export function headerPicturesXml(
	ctx: SaveContext,
	sheet: Worksheet,
	partName: string,
	rels: RelationshipSet,
	index: number,
): string {
	const { writer, source } = ctx;
	const images = Object.entries(sheet.headerFooterImages ?? {});
	if (!images.length || sheet.preserved.has('legacyDrawingHF')) return '';
	const target = writer.uniqueName((n) => `xl/drawings/vmlDrawing${n}.vml`, ctx.reserved);
	const links = new RelationshipSet();
	const { ids, blocks } = vmlAllocatorFor(ctx, source).allocate(images.length, index + 1);
	const shapes = images.map(([place, image], i) => {
		const bytes = source?.bytes(image.partName);
		if (!bytes?.length)
			throw new Error(`Cannot save the missing header picture on "${sheet.name}".`);
		if (!writer.has(image.partName)) writer.add(image.partName, bytes, image.contentType);
		const id = links.ensure(REL.image, relativePartTarget(target, image.partName));
		return (
			`<v:shape id="${escapeAttr(place)}" o:spid="_x0000_s${ids[i]}" type="#_x0000_t75" ` +
			`style='position:absolute;margin-left:0;margin-top:0;width:${image.widthPt}pt;height:${image.heightPt}pt;z-index:${i + 1}'>` +
			`<v:imagedata o:relid="${id}" o:title="${escapeAttr(image.title ?? '')}"/><o:lock v:ext="edit" rotation="t"/></v:shape>`
		);
	});
	writer.add(
		target,
		`<xml xmlns:v="${NS.v}" xmlns:o="${NS.o}" xmlns:x="${NS.xv}"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${blocks.join(',')}"/></o:shapelayout>${PICTURE_TYPE}${shapes.join('')}</xml>`,
		CONTENT_TYPES.vml,
	);
	writer.rels(target, links);
	return `<legacyDrawingHF r:id="${rels.add(REL.vmlDrawing, relativePartTarget(partName, target))}"/>`;
}
