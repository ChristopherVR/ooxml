// A moved or resized form control keeps its position in three places, which Excel reads in turn:
// the drawing anchor of its shape (inside `mc:AlternateContent`, with the shape's `a:xfrm`), the
// `controlPr/anchor` of the sheet's `<control>` and the `x:Anchor` of its legacy VML shape. The
// save rewrites all three from the model's anchor; a control that was not moved stays as read.
import { NS, buildXml, first, parseXml, type XmlElement } from '../../xml/index';
import { anchorToPixelBox } from '../layout/anchors';
import { createGridMetrics } from '../layout/metrics';
import type { DrawingAnchor, FormControlObject, Worksheet } from '../model';

const EMU_PER_PIXEL = 9525;
type Marker = DrawingAnchor['from'];

const markerFields = (marker: Marker) =>
	[
		['col', marker.col],
		['colOff', Math.round(marker.colOffset)],
		['row', marker.row],
		['rowOff', Math.round(marker.rowOffset)],
	] as const;

/** Sets the cell markers of an anchor element (`xdr:from`, `xdr:to` children). */
function setMarker(parent: XmlElement | undefined, marker: Marker | undefined): void {
	if (!parent || !marker) return;
	for (const [name, value] of markerFields(marker)) {
		const node = first(parent, name, NS.xdr);
		if (node) node.textContent = String(value);
	}
}

/** The control's `mc:AlternateContent` with the anchor and shape frame moved to `anchor`. */
export function movedControlDrawingXml(
	sourceXml: string,
	anchor: DrawingAnchor,
	sheet: Worksheet,
): string {
	let doc: ReturnType<typeof parseXml>;
	try {
		doc = parseXml(sourceXml, { label: 'XLSX drawing' });
	} catch {
		return sourceXml;
	}
	const box = anchorToPixelBox(sheet, anchor, createGridMetrics(sheet, { zoom: 100 }));
	for (const name of ['twoCellAnchor', 'oneCellAnchor']) {
		for (const element of Array.from(doc.getElementsByTagNameNS(NS.xdr, name))) {
			setMarker(first(element, 'from', NS.xdr), anchor.from);
			setMarker(first(element, 'to', NS.xdr), anchor.to);
			const ext = first(element, 'ext', NS.xdr);
			if (ext) {
				ext.setAttribute('cx', String(Math.round(box.w * EMU_PER_PIXEL)));
				ext.setAttribute('cy', String(Math.round(box.h * EMU_PER_PIXEL)));
			}
		}
	}
	for (const xfrm of Array.from(doc.getElementsByTagNameNS(NS.a, 'xfrm'))) {
		const off = first(xfrm, 'off', NS.a);
		const ext = first(xfrm, 'ext', NS.a);
		off?.setAttribute('x', String(Math.round(box.x * EMU_PER_PIXEL)));
		off?.setAttribute('y', String(Math.round(box.y * EMU_PER_PIXEL)));
		ext?.setAttribute('cx', String(Math.round(box.w * EMU_PER_PIXEL)));
		ext?.setAttribute('cy', String(Math.round(box.h * EMU_PER_PIXEL)));
	}
	return buildXml(doc);
}

/** `<from>` or `<to>` with the marker's values, keeping the prefix the fragment uses. */
function markerXml(tag: string, inner: string, marker: Marker): string {
	const prefix = /<([\w.-]+:)?col\b/.exec(inner)?.[1] ?? 'xdr:';
	// Kept fragments declare their namespaces themselves: so does the rewritten marker.
	const declare = prefix ? ` xmlns:${prefix.slice(0, -1)}="${NS.xdr}"` : '';
	return `<${tag}${declare}>${markerFields(marker)
		.map(([name, value]) => `<${prefix}${name}>${value}</${prefix}${name}>`)
		.join('')}</${tag}>`;
}

const QNAME = /<([\w.-]+(?::[\w.-]+)?)/y;
const localName = (qname: string) => qname.slice(qname.indexOf(':') + 1);

/**
 * Replaces each `<name ...>...</name>` element whose local name `accept`s, scanning `xml` once:
 * `replace` gets the whole element, its qualified name, its start tag and its content. Empty and
 * unclosed elements stay as they are. Linear in the input: an element's end is searched for once,
 * and a name found without a closing tag is never searched for again.
 */
function replaceElements(
	xml: string,
	accept: (local: string) => boolean,
	replace: (whole: string, qname: string, startTag: string, inner: string) => string,
): string {
	const unclosed = new Set<string>();
	let out = '';
	let copied = 0;
	let at = xml.indexOf('<');
	while (at >= 0) {
		QNAME.lastIndex = at;
		const qname = QNAME.exec(xml)?.[1];
		if (!qname || !accept(localName(qname))) {
			at = xml.indexOf('<', at + 1);
			continue;
		}
		const startEnd = xml.indexOf('>', at);
		if (startEnd < 0) break;
		const closeTag = `</${qname}>`;
		const close =
			xml[startEnd - 1] === '/' || unclosed.has(qname) ? -1 : xml.indexOf(closeTag, startEnd);
		if (close < 0) {
			if (xml[startEnd - 1] !== '/') unclosed.add(qname);
			at = xml.indexOf('<', startEnd);
			continue;
		}
		const end = close + closeTag.length;
		const inner = xml.slice(startEnd + 1, close);
		out +=
			xml.slice(copied, at) +
			replace(xml.slice(at, end), qname, xml.slice(at, startEnd + 1), inner);
		copied = end;
		at = xml.indexOf('<', end);
	}
	return out + xml.slice(copied);
}

/** The sheet's kept `<controls>` fragments with each moved control's `controlPr/anchor` updated. */
export function movedControlsFragments(
	fragments: readonly string[],
	controls: readonly FormControlObject[],
): string[] {
	const moved = controls.filter((control) => control.moved);
	if (!moved.length) return [...fragments];
	return fragments.map((fragment) =>
		replaceElements(
			fragment,
			(local) => local === 'control',
			(control, _qname, startTag) => {
				const id = /\bshapeId="(\d+)"/.exec(startTag)?.[1];
				const anchor = id && moved.find((item) => item.shapeId === Number(id))?.anchor;
				if (!anchor) return control;
				return replaceElements(
					control,
					(local) => local === 'from' || local === 'to',
					(whole, tag, _start, inner) => {
						const marker = localName(tag) === 'from' ? anchor.from : anchor.to;
						return marker ? markerXml(tag, inner, marker) : whole;
					},
				);
			},
		),
	);
}

/** The legacy VML drawing with each moved control's `x:Anchor` (cells and pixel offsets) updated. */
export function movedControlsVml(vml: string, controls: readonly FormControlObject[]): string {
	let out = vml;
	for (const control of controls) {
		const { from, to } = control.anchor;
		if (!control.moved || !to) continue;
		const start = out.indexOf(`id="_x0000_s${control.shapeId}"`);
		if (start < 0) continue;
		const end = out.indexOf('</v:shape>', start);
		const shape = out.slice(start, end < 0 ? undefined : end);
		const px = (emu: number) => Math.round(emu / EMU_PER_PIXEL);
		const value = [from.col, px(from.colOffset), from.row, px(from.rowOffset)]
			.concat([to.col, px(to.colOffset), to.row, px(to.rowOffset)])
			.join(', ');
		const next = shape.replace(
			/(<([\w.-]+:)?Anchor\b[^>]*>)[-,+\d\s]+(<\/\2Anchor\s*>)/,
			(_, open: string, _prefix: string, close: string) => `${open}\n    ${value}${close}`,
		);
		out = out.slice(0, start) + next + out.slice(start + shape.length);
	}
	return out;
}
