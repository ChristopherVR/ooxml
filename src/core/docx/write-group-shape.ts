// Writes the DrawingML artwork shared by standalone shapes and WordprocessingML group members.
import { drawingColorXml, drawingFillXml } from '../drawingml/index';
import { CHART_GRAPHIC_URI } from './chart-model';
import { WPG_NS } from './group-shape';
import { writeDrawingTransform } from './drawing-transform';
import type { DrawingColor, DrawingFill } from '../drawingml/index';
import { drawingLineXml } from '../drawingml/write-line';
import { parseXml } from '../xml/index';
import type { InlineImage } from './model';
import type { GroupShapeChild, ShapeSpec } from './shape-model';
import { A_NS, W_NS, WPS_NS } from './shape-parse';
import { EMU_PER_PIXEL } from './units';
import { makeNS, makeW, REL_NS, type XmlDocument, type XmlElement } from './xml';

const el = (doc: XmlDocument, ns: string, name: string) => makeNS(doc, ns, name);
const add = (parent: XmlElement, ...items: XmlElement[]) => {
	for (const item of items) parent.appendChild(item);
	return parent;
};
const emu = (px: number) => String(Math.max(1, Math.round(px * EMU_PER_PIXEL)));
const attrs = (element: XmlElement, values: Record<string, string>) => {
	for (const [name, value] of Object.entries(values)) element.setAttribute(name, value);
	return element;
};

/** The shared writers repeat `xmlns:a` on every fragment; the document's own declaration serves. */
function dropDeclarations(element: XmlElement): void {
	if (element.getAttribute('xmlns:a') === A_NS) element.removeAttribute('xmlns:a');
	for (const node of Array.from(element.childNodes))
		if (node.nodeType === 1) dropDeclarations(node as XmlElement);
}

function importFragment(doc: XmlDocument, xml: string): XmlElement[] {
	const wrapper = parseXml(`<w xmlns:a="${A_NS}">${xml}</w>`).documentElement;
	return Array.from(wrapper.childNodes)
		.filter((node): node is XmlElement => node.nodeType === 1)
		.map((node) => {
			const imported = doc.importNode(node, true) as XmlElement;
			dropDeclarations(imported);
			return imported;
		});
}

const srgb = (fill: DrawingFill | undefined): string | undefined =>
	fill?.kind === 'solid' && fill.color.kind === 'srgb' ? fill.color.value : undefined;

/**
 * The colour written on the shape's text runs: the one its runs had, none where the shape's style
 * gives the text its colour (`fontRef`, as Word draws it), or one that stays readable on an
 * explicit fill (the default style's white needs none).
 */
function explicitTextColor(spec: ShapeSpec): string | undefined {
	if (spec.textColor) return spec.textColor;
	if (spec.fontColor || !spec.fill) return undefined;
	if (spec.fill.kind === 'none') return '000000';
	const hex = srgb(spec.fill);
	if (!hex || !/^[0-9a-f]{6}$/i.test(hex)) return undefined;
	const channel = (i: number) => Number.parseInt(hex.slice(i, i + 2), 16) / 255;
	const light = 0.2126 * channel(0) + 0.7152 * channel(2) + 0.0722 * channel(4) > 0.6;
	return light ? '000000' : undefined;
}

function textParagraphs(doc: XmlDocument, lines: readonly string[], color?: string): XmlElement[] {
	return lines.map((line) => {
		const paragraph = makeW(doc, 'p');
		const props = makeW(doc, 'pPr');
		const jc = makeW(doc, 'jc');
		jc.setAttributeNS(W_NS, 'w:val', 'center');
		add(paragraph, add(props, jc));
		if (line) {
			const run = makeW(doc, 'r');
			if (color) {
				const rPr = makeW(doc, 'rPr');
				const c = makeW(doc, 'color');
				c.setAttributeNS(W_NS, 'w:val', color);
				add(run, add(rPr, c));
			}
			const t = makeW(doc, 't');
			if (/^\s|\s$/.test(line))
				t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
			t.textContent = line;
			add(paragraph, add(run, t));
		}
		return paragraph;
	});
}

/** Whether a shape was read without a `wps:style`: it sets its own fill and outline, or has none. */
const hasNoStyle = ({ fill, line, fillRef, lineRef, effectRef, fontColor }: ShapeSpec) =>
	Boolean(fill && line?.fill) && !fillRef && !lineRef && !effectRef && !fontColor;

function shapeStyle(doc: XmlDocument, spec: ShapeSpec): XmlElement {
	const styled = (name: string, idx: string, color?: DrawingColor) =>
		add(
			attrs(el(doc, A_NS, `a:${name}`), { idx }),
			...(color ? importFragment(doc, drawingColorXml(color)) : []),
		);
	const ref = (name: string, idx: string, scheme: string, shade?: string) => {
		const node = attrs(el(doc, A_NS, `a:${name}`), { idx });
		const color = attrs(el(doc, A_NS, 'a:schemeClr'), { val: scheme });
		if (shade) add(color, attrs(el(doc, A_NS, 'a:shade'), { val: shade }));
		return add(node, color);
	};
	return add(
		el(doc, WPS_NS, 'wps:style'),
		spec.lineRef
			? styled('lnRef', String(spec.lineRef.index), spec.lineRef.color)
			: ref('lnRef', '2', 'accent1', '50000'),
		spec.fillRef
			? styled('fillRef', String(spec.fillRef.index), spec.fillRef.color)
			: ref('fillRef', '1', 'accent1'),
		spec.effectRef?.color
			? styled('effectRef', String(spec.effectRef.index), spec.effectRef.color)
			: ref('effectRef', String(spec.effectRef?.index ?? 0), 'accent1'),
		spec.fontColor ? styled('fontRef', 'minor', spec.fontColor) : ref('fontRef', 'minor', 'lt1'),
	);
}

function geometry(doc: XmlDocument, spec: ShapeSpec): XmlElement[] {
	const prst = attrs(el(doc, A_NS, 'a:prstGeom'), { prst: spec.preset });
	const avLst = el(doc, A_NS, 'a:avLst');
	for (const [name, value] of Object.entries(spec.adjustments ?? {}))
		add(avLst, attrs(el(doc, A_NS, 'a:gd'), { name, fmla: `val ${Math.round(value)}` }));
	const nodes: XmlElement[] = spec.customGeometryXml
		? importFragment(doc, spec.customGeometryXml)
		: [add(prst, avLst)];
	if (spec.fill) {
		const xml = drawingFillXml(spec.fill);
		if (xml) nodes.push(...importFragment(doc, xml));
	}
	if (spec.line) nodes.push(...importFragment(doc, drawingLineXml(spec.line)));
	return nodes;
}

export function shapeElement(
	doc: XmlDocument,
	image: Pick<InlineImage, 'widthPx' | 'heightPx' | 'textBoxContent'>,
	spec: ShapeSpec,
	x = 0,
	y = 0,
): XmlElement {
	const xfrm = el(doc, A_NS, 'a:xfrm');
	writeDrawingTransform(xfrm, spec);
	add(
		xfrm,
		attrs(el(doc, A_NS, 'a:off'), {
			x: String(Math.round(x * EMU_PER_PIXEL)),
			y: String(Math.round(y * EMU_PER_PIXEL)),
		}),
		attrs(el(doc, A_NS, 'a:ext'), { cx: emu(image.widthPx), cy: emu(image.heightPx) }),
	);
	const spPr = add(el(doc, WPS_NS, 'wps:spPr'), xfrm, ...geometry(doc, spec));
	const wsp = add(
		el(doc, WPS_NS, 'wps:wsp'),
		attrs(el(doc, WPS_NS, 'wps:cNvSpPr'), spec.textBoxFrame ? { txBox: '1' } : {}),
		spPr,
	);
	// Rich text keeps the colour it has: black without a style, and never the white of a new shape.
	if (!hasNoStyle(spec) || !(spec.textBoxFrame || image.textBoxContent?.blocks.length))
		add(wsp, shapeStyle(doc, spec));
	if (spec.text?.length) {
		const content = add(
			el(doc, W_NS, 'w:txbxContent'),
			...textParagraphs(doc, spec.text, explicitTextColor(spec)),
		);
		add(wsp, add(el(doc, WPS_NS, 'wps:txbx'), content));
	}
	const body = attrs(el(doc, WPS_NS, 'wps:bodyPr'), {
		rot: '0',
		vert: image.textBoxContent?.vertical ?? 'horz',
		wrap: 'square',
		lIns: '91440',
		tIns: '45720',
		rIns: '91440',
		bIns: '45720',
		anchor: 'ctr',
		anchorCtr: '0',
	});
	add(wsp, add(body, el(doc, A_NS, 'a:noAutofit')));
	return wsp;
}

function groupChartElement(
	doc: XmlDocument,
	child: Extract<GroupShapeChild, { chart: object }>,
): XmlElement {
	const { xPx, yPx, widthPx, heightPx, chart, graphicUri } = child;
	const properties = attrs(el(doc, WPG_NS, 'wpg:cNvPr'), {
		id: chart.id ?? '0',
		name: chart.name ?? 'Chart',
		...(child.altText ? { descr: child.altText } : {}),
	});
	const transform = add(
		el(doc, WPG_NS, 'wpg:xfrm'),
		attrs(el(doc, A_NS, 'a:off'), {
			x: String(Math.round(xPx * EMU_PER_PIXEL)),
			y: String(Math.round(yPx * EMU_PER_PIXEL)),
		}),
		attrs(el(doc, A_NS, 'a:ext'), { cx: emu(widthPx), cy: emu(heightPx) }),
	);
	const chartRef = el(doc, graphicUri, graphicUri === CHART_GRAPHIC_URI ? 'c:chart' : 'cx:chart');
	if (chart.relId) chartRef.setAttributeNS(REL_NS, 'r:id', chart.relId);
	const data = add(attrs(el(doc, A_NS, 'a:graphicData'), { uri: graphicUri }), chartRef);
	return add(
		el(doc, WPG_NS, 'wpg:graphicFrame'),
		properties,
		el(doc, WPG_NS, 'wpg:cNvFrPr'),
		transform,
		add(el(doc, A_NS, 'a:graphic'), data),
	);
}

export function groupElement(
	doc: XmlDocument,
	image: Pick<InlineImage, 'widthPx' | 'heightPx'>,
	spec: ShapeSpec,
	x = 0,
	y = 0,
	tag: 'wgp' | 'grpSp' = 'wgp',
): XmlElement {
	const child = spec.groupExtent;
	const xfrm = add(
		el(doc, A_NS, 'a:xfrm'),
		attrs(el(doc, A_NS, 'a:off'), {
			x: String(Math.round(x * EMU_PER_PIXEL)),
			y: String(Math.round(y * EMU_PER_PIXEL)),
		}),
		attrs(el(doc, A_NS, 'a:ext'), { cx: emu(image.widthPx), cy: emu(image.heightPx) }),
		attrs(el(doc, A_NS, 'a:chOff'), {
			x: String(Math.round((child?.xPx ?? 0) * EMU_PER_PIXEL)),
			y: String(Math.round((child?.yPx ?? 0) * EMU_PER_PIXEL)),
		}),
		attrs(el(doc, A_NS, 'a:chExt'), {
			cx: emu(child?.widthPx ?? image.widthPx),
			cy: emu(child?.heightPx ?? image.heightPx),
		}),
	);
	writeDrawingTransform(xfrm, spec);
	return add(
		el(doc, WPG_NS, `wpg:${tag}`),
		el(doc, WPG_NS, 'wpg:cNvGrpSpPr'),
		add(el(doc, WPG_NS, 'wpg:grpSpPr'), xfrm),
		...(spec.groupChildren ?? []).map((member) => {
			if (member.chart) return groupChartElement(doc, member);
			const { shape, xPx, yPx, widthPx, heightPx } = member;
			// A group holding a picture is never rebuilt: its source XML is kept as read.
			if (!shape) throw new Error('A grouped picture cannot be written as a new group.');
			const size = {
				widthPx,
				heightPx,
				...(member.textBoxContent && { textBoxContent: member.textBoxContent }),
			};
			return shape.groupChildren
				? groupElement(doc, size, shape, xPx, yPx, 'grpSp')
				: shapeElement(doc, size, shape, xPx, yPx);
		}),
	);
}
