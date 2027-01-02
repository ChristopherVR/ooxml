// The shapes, pictures and charts in the markup of a drawing. Apart from `drawing-macros.ts`, since
// what follows inserted rows needs them and no macro.
import { NS, elements, type XmlElement } from '../../xml/index';

const frames = new Set(['sp', 'cxnSp', 'pic', 'graphicFrame', 'grpSp']);
const anchors = new Set(['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor']);

/** Walk only actual DrawingML members. Extension payloads, alternate branches
 * and embedded documents can belong to another application or project. */
export function drawingMacroFrames(root: XmlElement): XmlElement[] {
	const result: XmlElement[] = [];
	const pending = [root];
	for (const node of pending) {
		if (node.namespaceURI !== NS.xdr) continue;
		if (frames.has(node.localName)) result.push(node);
		if (node.localName === 'grpSp' || (node === root && anchors.has(node.localName)))
			for (const child of elements(node)) pending.push(child);
	}
	return result;
}
