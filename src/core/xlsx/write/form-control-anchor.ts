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

/** The sheet's kept `<controls>` fragments with each moved control's `controlPr/anchor` updated. */
export function movedControlsFragments(
	fragments: readonly string[],
	controls: readonly FormControlObject[],
): string[] {
	const moved = controls.filter((control) => control.moved);
	if (!moved.length) return [...fragments];
	return fragments.map((fragment) =>
		fragment.replace(
			/<((?:[\w.-]+:)?control)\b[^>]*\bshapeId="(\d+)"[^>]*>[\s\S]*?<\/\1>/g,
			(control, _tag: string, id: string) => {
				const anchor = moved.find((item) => item.shapeId === Number(id))?.anchor;
				if (!anchor) return control;
				return control.replace(
					/<((?:[\w.-]+:)?(from|to))>([\s\S]*?)<\/\1>/g,
					(whole, tag: string, side: string, inner: string) => {
						const marker = side === 'from' ? anchor.from : anchor.to;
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
