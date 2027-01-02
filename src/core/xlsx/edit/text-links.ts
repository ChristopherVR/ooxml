// The cell a shape or text box shows the text of (`xdr:sp/@textlink`). The model has no field for
// it: it is in the markup that is saved, of the shape itself or of the group around it.
import { buildXml, parseXml } from '../../xml/index';
import type { DrawingObject } from '../model';
import type { ShapeNode } from '../model-shapes';
import { drawingMacroFrames } from './drawing-macros';

const LINKED = /\btextlink\s*=\s*["'][^"']/;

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

/**
 * Puts `change(link)` for the link of each shape of `drawing`, those in groups included, in the
 * order of the markup. Shapes without a link are asked for (as '') only when `all` is set.
 */
export function changeTextLinks(
	drawing: DrawingObject,
	change: (link: string) => string,
	all = false,
): void {
	if (drawing.kind !== 'unsupported') return;
	const next = (xml: string): string => (all || LINKED.test(xml) ? changed(xml, change) : xml);
	const visit = (node: ShapeNode): void => {
		if (node.sourceShapeXml) node.sourceShapeXml = next(node.sourceShapeXml);
		for (const child of node.children ?? []) visit(child);
	};
	if (drawing.sourceXml) drawing.sourceXml = next(drawing.sourceXml);
	if (drawing.shape) visit(drawing.shape);
}
