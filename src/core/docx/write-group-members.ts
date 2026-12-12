// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Saves edits to single members of a drawing group (`wpg:wgp`) or canvas (`wpc:wpc`) by patching
// only the changed members' elements in the drawing read from the file: a moved, resized or
// turned member gets its `a:xfrm`, a recoloured one its fill or outline, an edited text its
// `wps:txbx`, and a deleted one is removed. Every other element is left as read, so the rest of
// the group keeps its XML byte for byte. Anything else (a member added, reordered or otherwise
// changed) is not patchable, and the caller rebuilds or keeps the drawing.
import { drawingFillXml } from '../drawingml/index';
import { drawingLineXml } from '../drawingml/write-line';
import { parseXml } from '../xml/index';
import { groupMemberTransform } from './group-member-edit';
import { WPC_NS, WPG_NS } from './group-shape';
import type { GroupShapeChild, ShapeSpec } from './shape-model';
import { A_NS, WPS_NS } from './shape-parse';
import { EMU_PER_PIXEL } from './units';
import { shapeElement } from './write-group-shape';
import { isElement, type XmlDocument, type XmlElement } from './xml';

const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const FILLS = ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'];

const elements = (parent: XmlElement | undefined): XmlElement[] =>
	parent ? Array.from(parent.childNodes).filter(isElement) : [];
const child = (parent: XmlElement | undefined, ns: string, local: string) =>
	elements(parent).find((node) => node.namespaceURI === ns && node.localName === local);

/** The group element of a drawing: a canvas, or the first group. */
export function groupNode(drawing: XmlElement): XmlElement | undefined {
	return (drawing.getElementsByTagNameNS(WPC_NS, 'wpc')[0] ??
		drawing.getElementsByTagNameNS(WPG_NS, 'wgp')[0]) as XmlElement | undefined;
}

/** A member's shape properties (`spPr`) and transform. */
function memberParts(member: XmlElement) {
	const spPr =
		child(member, WPS_NS, 'spPr') ??
		child(member, PIC_NS, 'spPr') ??
		child(member, WPG_NS, 'grpSpPr') ??
		child(member, A_NS, 'spPr');
	const xfrm = child(spPr, A_NS, 'xfrm') ?? child(member, WPG_NS, 'xfrm');
	return { spPr, xfrm };
}

function fragment(doc: XmlDocument, xml: string): XmlElement | undefined {
	const parsed = parseXml(`<w xmlns:a="${A_NS}">${xml}</w>`).documentElement;
	const node = elements(parsed)[0];
	if (!node) return undefined;
	const imported = doc.importNode(node, true) as XmlElement;
	// The document declares the namespace; the fragment's own declarations are dropped.
	for (const item of [imported, ...Array.from(imported.getElementsByTagName('*'))])
		if (item.getAttribute('xmlns:a') === A_NS) item.removeAttribute('xmlns:a');
	return imported;
}

const emu = (px: number) => String(Math.round(px * EMU_PER_PIXEL));
const same = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);

/** What of a member this writer can patch, set aside to compare the rest. */
function rest(member: GroupShapeChild) {
	const { xPx: _x, yPx: _y, widthPx: _w, heightPx: _h, textBoxContent: _t, ...other } = member;
	if (other.shape) {
		const {
			rotation: _r,
			flipH: _fh,
			flipV: _fv,
			fill: _f,
			line: _l,
			text: _x2,
			groupTextSizePt: _s,
			...shape
		} = other.shape as ShapeSpec & { groupTextSizePt?: number };
		return { ...other, shape };
	}
	if (other.picture) {
		const { outline: _o, transform, ...picture } = other.picture;
		const { rotation: _r, flipH: _fh, flipV: _fv, ...turn } = transform ?? {};
		return { ...other, picture: { ...picture, transform: turn } };
	}
	return other;
}

type Patch = () => void;

function memberPatch(
	doc: XmlDocument,
	element: XmlElement,
	before: GroupShapeChild,
	after: GroupShapeChild,
): Patch[] | undefined {
	if (!same(rest(before), rest(after))) return undefined;
	const { spPr, xfrm } = memberParts(element);
	const patches: Patch[] = [];
	const turned = (member: GroupShapeChild) => groupMemberTransform(member);
	const moved =
		before.xPx !== after.xPx ||
		before.yPx !== after.yPx ||
		before.widthPx !== after.widthPx ||
		before.heightPx !== after.heightPx;
	if (moved || !same(turned(before), turned(after))) {
		const off = child(xfrm, A_NS, 'off');
		const ext = child(xfrm, A_NS, 'ext');
		if (!xfrm || !off || !ext) return undefined;
		patches.push(() => {
			if (moved) {
				off.setAttribute('x', emu(after.xPx));
				off.setAttribute('y', emu(after.yPx));
				ext.setAttribute('cx', emu(after.widthPx));
				ext.setAttribute('cy', emu(after.heightPx));
			}
			const { rotation, flipH, flipV } = turned(after);
			const set = (name: string, value: string | undefined) =>
				value ? xfrm.setAttribute(name, value) : xfrm.removeAttribute(name);
			set('rot', rotation ? String(Math.round(rotation * 60000)) : undefined);
			set('flipH', flipH ? '1' : undefined);
			set('flipV', flipV ? '1' : undefined);
		});
	}
	const fill = (member: GroupShapeChild) => member.shape?.fill;
	if (!same(fill(before), fill(after))) {
		if (!spPr || !after.shape) return undefined;
		const next = fill(after);
		const xml = next && drawingFillXml(next);
		if (next && !xml) return undefined;
		patches.push(() => {
			const old = elements(spPr).find(
				(node) => node.namespaceURI === A_NS && FILLS.includes(node.localName),
			);
			const created = xml ? fragment(doc, xml) : undefined;
			const geometry = elements(spPr).find(
				(node) => node.namespaceURI === A_NS && ['prstGeom', 'custGeom'].includes(node.localName),
			);
			if (old && created) spPr.replaceChild(created, old);
			else if (old) spPr.removeChild(old);
			else if (created) spPr.insertBefore(created, geometry?.nextSibling ?? null);
		});
	}
	const line = (member: GroupShapeChild) => member.shape?.line ?? member.picture?.outline;
	if (!same(line(before), line(after))) {
		if (!spPr) return undefined;
		const next = line(after);
		patches.push(() => {
			const old = child(spPr, A_NS, 'ln');
			const created = next ? fragment(doc, drawingLineXml(next)) : undefined;
			if (old && created) spPr.replaceChild(created, old);
			else if (old) spPr.removeChild(old);
			else if (created) {
				// After the fill or the geometry, before the effects.
				const anchor = elements(spPr).find(
					(node) =>
						node.namespaceURI === A_NS &&
						['effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'].includes(node.localName),
				);
				spPr.insertBefore(created, anchor ?? null);
			}
		});
	}
	const text = (member: GroupShapeChild) => member.shape?.text;
	if (!same(text(before), text(after)) || (before.textBoxContent && !after.textBoxContent)) {
		if (!after.shape || element.namespaceURI !== WPS_NS) return undefined;
		const built = shapeElement(
			doc,
			{ widthPx: after.widthPx, heightPx: after.heightPx },
			after.shape,
		);
		const created = child(built, WPS_NS, 'txbx');
		patches.push(() => {
			const old = child(element, WPS_NS, 'txbx');
			if (old && created) element.replaceChild(created, old);
			else if (old) element.removeChild(old);
			else if (created) element.insertBefore(created, child(element, WPS_NS, 'bodyPr') ?? null);
		});
	}
	return patches;
}

/**
 * Patches the edited members of the group in `drawing` from `before` to `after` (both read with
 * the members' `sourceIndex`). Returns false, changing nothing, when the edit is not one of
 * member moves, turns, fills, outlines, texts or deletions.
 */
export function patchGroupMembers(
	doc: XmlDocument,
	drawing: XmlElement,
	before: ShapeSpec,
	after: ShapeSpec,
): boolean {
	const group = groupNode(drawing);
	const sourced = (shape: ShapeSpec) =>
		(shape.groupChildren ?? []).filter((member) => member.sourceIndex !== undefined);
	const unsourced = (shape: ShapeSpec) =>
		(shape.groupChildren ?? []).filter((member) => member.sourceIndex === undefined);
	const { groupChildren: _b, ...frameBefore } = before;
	const { groupChildren: _a, ...frameAfter } = after;
	if (!group || !same(frameBefore, frameAfter) || !same(unsourced(before), unsourced(after)))
		return false;
	const old = new Map(sourced(before).map((member) => [member.sourceIndex!, member]));
	const kept = sourced(after);
	// Members keep their order (their stacking); none is new.
	if (
		kept.some(
			(member, at) =>
				!old.has(member.sourceIndex!) || (at && kept[at - 1]!.sourceIndex! >= member.sourceIndex!),
		)
	)
		return false;
	const children = elements(group);
	const patches: Patch[] = [];
	for (const [index, member] of old) {
		const element = children[index];
		if (!element) return false;
		const next = kept.find((item) => item.sourceIndex === index);
		if (!next) {
			patches.push(() => group.removeChild(element));
			continue;
		}
		if (same(member, next)) continue;
		const changes = memberPatch(doc, element, member, next);
		if (!changes) return false;
		patches.push(...changes);
	}
	for (const patch of patches) patch();
	return true;
}
