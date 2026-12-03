import { parseDrawingShapeStyle } from '../../drawingml/shape-style-refs';
import { parseDrawingGeometry, parseTransform } from '../../drawingml/drawing-geometry';
import { parseDrawingLine } from '../../drawingml/drawing-fill';
import { svgPictureRelationship } from '../../drawingml/svg-picture';
import { parsePictureLayout } from '../../drawingml/picture-layout';
import { parsePictureEffects } from '../../drawingml/picture-effects';
import { parsePictureCrop } from '../../drawingml/picture-crop';
import { readScene3DValues, readText3DValues } from '../../drawingml/read-3d-values';
import { DOM_3D_READER } from '../../drawingml/read-text-3d';
import { NS, elements, first, parseXml, relAttr, type XmlElement } from '../../xml/index';
import type { DrawingAnchor, DrawingObject } from '../model';
import { parseChart } from './chart';
import { readChartExFrame } from './chart-ex';
import { readChartPaletteId, readChartStylePart } from './chart-colors';
import type { SourceIndex } from './package';
import { readSlicerFrame } from '../slicer/frame';
import { SMART_ART_GRAPHIC_URI, smartArtFrame } from './smart-art';
import { readFormControlFrame } from './form-control';
import { embeddedPicture, readModel3D, type EmbeddedObjectDeclarations } from './local-object';
import { readShapeNode } from './shape';
import { readDrawingShadow } from './drawing-format';
import { readInkFrame } from './ink';
import { att, boolAttr, selfContainedXml } from './xml-util';

const xdr = (parent: ParentNode | null | undefined, local: string) => first(parent, local, NS.xdr);
const int = (parent: XmlElement | undefined, local: string): number =>
	Math.round(Number(xdr(parent, local)?.textContent ?? 0)) || 0;

function marker(node: XmlElement | undefined) {
	return {
		col: int(node, 'col'),
		colOffset: int(node, 'colOff'),
		row: int(node, 'row'),
		rowOffset: int(node, 'rowOff'),
	};
}

export function readAnchor(anchor: XmlElement): DrawingAnchor {
	if (anchor.localName === 'absoluteAnchor') {
		const pos = xdr(anchor, 'pos');
		const result: DrawingAnchor = {
			from: {
				row: 0,
				col: 0,
				colOffset: Number(att(pos, 'x') ?? 0),
				rowOffset: Number(att(pos, 'y') ?? 0),
			},
		};
		const ext = xdr(anchor, 'ext');
		if (ext) result.ext = { cx: Number(att(ext, 'cx') ?? 0), cy: Number(att(ext, 'cy') ?? 0) };
		return result;
	}
	const result: DrawingAnchor = { from: marker(xdr(anchor, 'from')) };
	const to = xdr(anchor, 'to');
	if (to) result.to = marker(to);
	const ext = xdr(anchor, 'ext');
	if (ext) result.ext = { cx: Number(att(ext, 'cx') ?? 0), cy: Number(att(ext, 'cy') ?? 0) };
	return result;
}

const ANCHOR_PARTS = new Set(['from', 'to', 'ext', 'pos', 'clientData']);

/** The non-visual properties (`cNvPr`) of a drawing object. */
function nonVisual(content: XmlElement): XmlElement | undefined {
	const nv = elements(content).find((node) => node.localName?.startsWith('nv'));
	return xdr(nv, 'cNvPr');
}

function describe(content: XmlElement): string {
	switch (content.localName) {
		case 'sp':
			return xdr(content, 'nvSpPr') && att(xdr(xdr(content, 'nvSpPr'), 'cNvSpPr'), 'txBox') === '1'
				? 'text box'
				: 'shape';
		case 'grpSp':
			return 'group';
		case 'cxnSp':
			return 'connector';
		case 'contentPart':
			return 'ink';
		case 'AlternateContent':
			return 'form control or extended object';
		default:
			return content.localName ?? 'object';
	}
}

/**
 * Reads a drawing part (`xdr:wsDr`) into drawing objects. Pictures, charts and SmartArt frames
 * are modelled (SmartArt parts are read later by `resolveSmartArt`); everything else becomes an unsupported object that keeps its anchor XML.
 */
export function parseDrawing(
	source: SourceIndex,
	partName: string,
	warn: (message: string) => void,
	embedded?: EmbeddedObjectDeclarations,
): DrawingObject[] {
	const xml = source.text(partName);
	if (!xml) return [];
	const root = parseXml(xml, { label: 'XLSX drawing' }).documentElement;
	const rels = source.rels(partName);
	const out: DrawingObject[] = [];
	for (const anchorEl of elements(root)) {
		if (anchorEl.localName === 'AlternateContent') {
			const control = readFormControlFrame(anchorEl, readAnchor);
			if (control) out.push(control);
			continue;
		}
		if (!['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor'].includes(anchorEl.localName ?? ''))
			continue;
		const anchor = readAnchor(anchorEl);
		const content = elements(anchorEl).find((node) => !ANCHOR_PARTS.has(node.localName ?? ''));
		const unsupported = (description: string): DrawingObject => ({
			kind: 'unsupported',
			anchor,
			description,
			sourceXml: selfContainedXml(anchorEl),
		});
		if (!content) continue;
		const ink = readInkFrame(source, partName, anchorEl, content, anchor);
		if (ink === null) {
			out.push(unsupported('ink'));
			continue;
		}
		if (ink) {
			out.push(ink);
			continue;
		}
		const cNvPr = nonVisual(content);
		const name = att(cNvPr, 'name');
		if (content.localName === 'pic') {
			const blipFill = xdr(content, 'blipFill');
			const blip = first(blipFill, 'blip', NS.a);
			const rel = rels.get(relAttr(blip, 'embed') ?? '');
			const target = rel ? source.target(partName, rel) : undefined;
			if (!target || !source.has(target)) {
				out.push(unsupported('linked picture'));
				continue;
			}
			const image: DrawingObject = {
				kind: 'image',
				anchor,
				sourceXml: selfContainedXml(anchorEl),
				...(blipFill ? { layout: parsePictureLayout(blipFill) } : {}),
				...(parsePictureCrop(blipFill) ? { crop: parsePictureCrop(blipFill)! } : {}),
				...(parsePictureEffects(blip).length ? { effects: parsePictureEffects(blip) } : {}),
				partName: target,
				contentType: source.contentType(target) ?? 'application/octet-stream',
			};
			const svgId = svgPictureRelationship(blip);
			const svgRel = svgId ? rels.get(svgId) : undefined;
			const svgPart = svgRel ? source.target(partName, svgRel) : undefined;
			if (svgPart && source.contentType(svgPart) === 'image/svg+xml' && source.has(svgPart))
				image.svgPartName = svgPart;
			const properties = xdr(content, 'spPr');
			const line = parseDrawingLine(first(properties, 'ln', NS.a));
			const shadow = readDrawingShadow(properties);
			if (line) image.line = line;
			if (shadow) image.shadow = shadow;
			const scene3d = first(properties, 'scene3d', NS.a);
			const shape3d = first(properties, 'sp3d', NS.a);
			if (scene3d) image.scene3d = readScene3DValues(scene3d, DOM_3D_READER);
			if (shape3d) image.shape3d = readText3DValues(shape3d, DOM_3D_READER);
			if (first(properties, 'effectDag', NS.a)) image.effectDag = true;
			if (image.effectDag || first(properties, 'effectLst', NS.a)) image.hasExplicitEffects = true;
			const style = parseDrawingShapeStyle(xdr(content, 'style'));
			if (style) image.style = style;
			const geometry = parseDrawingGeometry(properties);
			image.geometry = geometry.geometry;
			if ('adjustments' in geometry && geometry.adjustments)
				image.adjustments = geometry.adjustments;
			const transform = parseTransform(first(properties, 'xfrm', NS.a));
			const anchorMode = att(anchorEl, 'editAs');
			if (anchor.to && (anchorMode === 'oneCell' || anchorMode === 'absolute')) {
				const frame = transform?.frame;
				if (frame && frame.width > 0 && frame.height > 0)
					image.fixedExtent = { cx: frame.width, cy: frame.height };
			}
			if (transform?.rotation) image.rotation = transform.rotation;
			if (transform?.flipHorizontal) image.flipH = true;
			if (transform?.flipVertical) image.flipV = true;
			if (boolAttr(cNvPr, 'hidden')) image.hidden = true;
			if (name) image.name = name;
			const descr = att(cNvPr, 'descr');
			if (descr) image.description = descr;
			out.push(embeddedPicture(image, att(cNvPr, 'id'), embedded) ?? image);
			continue;
		}
		if (content.localName === 'graphicFrame') {
			const data = first(first(content, 'graphic', NS.a), 'graphicData', NS.a);
			const chartRef = first(data, 'chart', NS.c);
			const rel = rels.get(relAttr(chartRef, 'id') ?? '');
			const target = rel ? source.target(partName, rel) : undefined;
			const chartXml = target ? source.text(target) : undefined;
			if (target && chartXml) {
				try {
					const cuts = source.chartPoints.cuts;
					const chart = parseChart(chartXml, anchor, target, name, source.chartPoints);
					// The frame's alt text is what a reader is told the chart shows; a picture has
					// always kept its own, and the chart's was both unread and dropped on save.
					const frameDescr = att(cNvPr, 'descr');
					if (frameDescr) chart.description = frameDescr;
					if (source.chartPoints.cuts > cuts)
						warn(`Chart ${target} shows fewer blank points than it declares; all are saved.`);
					const id = readChartPaletteId(source, target);
					if (id !== undefined) chart.colorPalette = id;
					const style = readChartStylePart(source, target, warn);
					if (style) chart.styleDefinition = style;
					if (chart.editBlocked) warn(chart.editBlocked);
					out.push(chart);
				} catch {
					warn(`Chart ${target} could not be read; it is kept but not shown.`);
					out.push(unsupported('chart'));
				}
				continue;
			}
			const uri = att(data, 'uri') ?? '';
			if (data && uri === SMART_ART_GRAPHIC_URI) {
				out.push(smartArtFrame(data, anchor, name, selfContainedXml(anchorEl), partName));
				continue;
			}
			out.push(
				unsupported(
					uri.includes('diagram')
						? 'smartArt'
						: uri.includes('chartex')
							? 'chart (newer type)'
							: 'graphic frame',
				),
			);
			continue;
		}
		if (content.localName === 'AlternateContent') {
			const model = readModel3D(source, partName, content, anchorEl, anchor);
			if (model) {
				out.push(model);
				continue;
			}
			const frame = readSlicerFrame(content, anchor, selfContainedXml(anchorEl));
			if (frame) {
				out.push(frame);
				continue;
			}
			const extended = readChartExFrame(
				source,
				partName,
				content,
				anchor,
				selfContainedXml(anchorEl),
				name,
			);
			if (extended) {
				out.push(extended);
				continue;
			}
		}
		const shape = readShapeNode(content);
		out.push({ ...unsupported(describe(content)), ...(shape ? { shape } : {}) });
	}
	return out;
}
