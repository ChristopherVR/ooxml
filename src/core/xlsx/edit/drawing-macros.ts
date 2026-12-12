import { NS, buildXml, elements, parseXml, type XmlElement } from '../../xml/index';
import type { DrawingObject } from '../model';
import type { ShapeNode } from '../model-shapes';
import { buttonAssignment } from '../read/form-button';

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

/** The outer group XML is used on an ordinary save. Its members' XML is
 * used independently after Group, Ungroup or Regroup, including after undo. */
export function drawingMacroRename(qualified: ReadonlyMap<string, string | null>) {
	const cache = new Map<string, string>();
	const pending: (() => void)[] = [];
	function rewrite(xml: string): string {
		if (!xml.includes('macro')) return xml;
		const prior = cache.get(xml);
		if (prior !== undefined) return prior;
		const root = parseXml(xml, { label: 'Excel macro assignment' }).documentElement;
		let changed = false;
		for (const frame of drawingMacroFrames(root)) {
			const raw = frame.getAttribute('macro');
			if (!raw) continue;
			const name = buttonAssignment(raw);
			const next = name && qualified.get(name.toLowerCase());
			if (!next) continue;
			if (buttonAssignment(next) !== next)
				throw new Error('The macro assigned to this drawing is unavailable.');
			frame.setAttribute('macro', raw.trim().startsWith('[0]!') ? `[0]!${next}` : next);
			changed = true;
		}
		const result = changed ? buildXml(root) : xml;
		cache.set(xml, result);
		return result;
	}
	function visitShape(node: ShapeNode): void {
		if (node.sourceShapeXml) {
			const next = rewrite(node.sourceShapeXml);
			if (next !== node.sourceShapeXml)
				pending.push(() => {
					node.sourceShapeXml = next;
				});
		}
		if (node.member) visit(node.member);
		for (const child of node.children ?? []) visitShape(child);
	}
	function visit(drawing: DrawingObject): void {
		if (drawing.kind !== 'image' && drawing.kind !== 'chart' && drawing.kind !== 'unsupported')
			return;
		if (drawing.sourceXml) {
			const next = rewrite(drawing.sourceXml);
			if (next !== drawing.sourceXml)
				pending.push(() => {
					drawing.sourceXml = next;
				});
		}
		if (drawing.kind === 'unsupported' && drawing.shape) visitShape(drawing.shape);
	}
	return {
		visit,
		commit: () => {
			for (const apply of pending) apply();
		},
	};
}
