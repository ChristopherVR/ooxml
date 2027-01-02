// The cell a shape or text box shows the text of (`xdr:sp/@textlink`). The model has no field for
// it: it is in the markup that is saved, of the shape itself or of the group around it.
import { buildXml, parseXml } from '../../xml/index';
import type { DrawingObject, UnsupportedDrawingObject } from '../model';
import type { ShapeNode } from '../model-shapes';
import { drawingMacroFrames } from './drawing-macros';

const LINKS = /\btextlink\s*=\s*(?:"([^"]+)"|'([^']+)')/g;

/** Whether `change` changes a link in `xml`, as far as can be told without parsing it. */
function isAffected(xml: string, change: (link: string) => string): boolean {
	for (const [, double, single] of xml.matchAll(LINKS)) {
		const link = double ?? single!;
		if (link.includes('&') || change(link) !== link) return true;
	}
	return false;
}

/** Puts `change(link)` for the link of each shape in `xml`, '' for none. */
function changed(xml: string, change: (link: string) => string): string {
	const root = parseXml(xml, { label: 'Excel shape link' }).documentElement;
	let isChanged = false;
	for (const frame of drawingMacroFrames(root)) {
		if (frame.localName !== 'sp') continue;
		const link = frame.getAttribute('textlink') ?? '';
		const next = change(link);
		if (next === link) continue;
		frame.setAttribute('textlink', next);
		isChanged = true;
	}
	return isChanged ? buildXml(root) : xml;
}

/** The shape and those of the groups in it, level by level, as `drawingMacroFrames` has them. */
function nodesOf(shape: ShapeNode): ShapeNode[] {
	const nodes = [shape];
	for (const node of nodes) nodes.push(...(node.children ?? []));
	return nodes;
}

/** Puts `change(link)` for each link of the shapes of `drawing`, those in groups included. */
export function changeTextLinks(drawing: DrawingObject, change: (link: string) => string): void {
	if (drawing.kind !== 'unsupported') return;
	const filled = (link: string): string => link && change(link);
	const next = (xml: string): string => (isAffected(xml, filled) ? changed(xml, filled) : xml);
	if (drawing.sourceXml) drawing.sourceXml = next(drawing.sourceXml);
	for (const node of drawing.shape ? nodesOf(drawing.shape) : [])
		if (node.sourceShapeXml) node.sourceShapeXml = next(node.sourceShapeXml);
}

/**
 * The same for the n-th shape of a drawing, also where it has no link (''), level by level. Returns
 * how many shapes there are.
 */
export function changeLinksInOrder(
	drawing: UnsupportedDrawingObject,
	change: (link: string, n: number) => string,
): number {
	let n = 0;
	const next = (xml: string): string => changed(xml, (link) => change(link, n++));
	if (drawing.sourceXml) drawing.sourceXml = next(drawing.sourceXml);
	else
		for (const node of drawing.shape ? nodesOf(drawing.shape) : [])
			if (node.sourceShapeXml) node.sourceShapeXml = next(node.sourceShapeXml);
			else if (node.kind === 'shape') n++;
	return n;
}
