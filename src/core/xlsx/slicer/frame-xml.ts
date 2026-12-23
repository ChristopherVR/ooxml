// The drawing frame of a new slicer or timeline. It needs no parser, and spells its namespaces out,
// so a room can write one without the list of every Office namespace.
import { finiteNumberText } from '../../units/finite';
import type { DrawingAnchor, DrawingObject } from '../model';
import { escapeAttr } from '../write/xml-out';

const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006';
const COMPATIBILITY = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
export const SLICER_FRAME_URI = 'http://schemas.microsoft.com/office/drawing/2010/slicer';
export const TIMELINE_FRAME_URI = 'http://schemas.microsoft.com/office/drawing/2012/timeslicer';

/**
 * An object id no drawing of the sheet uses, for a new frame. An id of ten digits or more is left
 * out of the count: the next one after it may be more than a file can hold.
 */
export function nextFrameId(drawings: readonly DrawingObject[]): number {
	let last = 1;
	for (const drawing of drawings)
		if ('sourceXml' in drawing && drawing.sourceXml)
			for (const [tag] of drawing.sourceXml.matchAll(/<[\w:]*cNvPr\b[^>]*>/g))
				last = Math.max(last, Number(/\sid="(\d{1,9})"/.exec(tag)?.[1] ?? 1));
	return last + 1;
}

/**
 * A fresh frame for a slicer or timeline, with the "not supported" fallback Excel writes. The
 * fallback shape is the same object as the frame, so it takes the frame's id and name: a reader
 * sees one of the two, and no two slicers' fallbacks share an id.
 */
export function slicerFrameXml(
	kind: 'slicer' | 'timeline',
	name: string,
	id: number,
	anchor: DrawingAnchor,
	box: { x: number; y: number; cx: number; cy: number },
): string {
	const slicer = kind === 'slicer';
	const called = `name="${escapeAttr(name)}"`;
	const object = `<xdr:cNvPr id="${finiteNumberText(id)}" ${called}/>`;
	const uri = slicer ? SLICER_FRAME_URI : TIMELINE_FRAME_URI;
	const requires = slicer ? 'sle15' : 'tsle';
	const ns = slicer
		? 'xmlns:sle15="http://schemas.microsoft.com/office/drawing/2012/slicer"'
		: 'xmlns:tsle="http://schemas.microsoft.com/office/drawing/2012/timeslicer"';
	const tag = slicer
		? `<sle:slicer xmlns:sle="${uri}" ${called}/>`
		: `<tsle:timeslicer xmlns:tsle="${uri}" ${called}/>`;
	const note = slicer
		? 'This shape represents a table slicer. Table slicers are not supported in this version of Excel.'
		: 'Timeline: Works in Excel 2013 or higher. Do not move or resize.';
	const marker = (tag2: string, m: DrawingAnchor['from']) =>
		`<xdr:${tag2}><xdr:col>${m.col}</xdr:col><xdr:colOff>${Math.round(m.colOffset)}</xdr:colOff><xdr:row>${m.row}</xdr:row><xdr:rowOff>${Math.round(m.rowOffset)}</xdr:rowOff></xdr:${tag2}>`;
	const to = anchor.to ?? anchor.from;
	return (
		`<xdr:twoCellAnchor editAs="absolute" xmlns:xdr="${DRAWING}/spreadsheetDrawing" xmlns:a="${DRAWING}/main">${marker('from', anchor.from)}${marker('to', to)}` +
		`<mc:AlternateContent xmlns:mc="${COMPATIBILITY}"><mc:Choice ${ns} Requires="${requires}">` +
		`<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>${object}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
		`<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${uri}">${tag}</a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice>` +
		`<mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr>${object}<xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr>` +
		`<xdr:spPr><a:xfrm><a:off x="${Math.round(box.x)}" y="${Math.round(box.y)}"/><a:ext cx="${Math.round(box.cx)}" cy="${Math.round(box.cy)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr val="white"/></a:solidFill><a:ln w="1"><a:solidFill><a:prstClr val="green"/></a:solidFill></a:ln></xdr:spPr>` +
		`<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>${note}</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor>`
	);
}
