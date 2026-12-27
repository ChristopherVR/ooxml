// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Reads a `wps:wsp` drawing shape: preset geometry, fill, outline and text. The geometry, fill and
// outline readers are the shared DrawingML ones.
import { parseDrawingColorIn } from '../drawingml/drawing-color';
import { parseDrawingEffects } from '../drawingml/drawing-effects';
import { parseDrawingFill, parseDrawingLine } from '../drawingml/drawing-fill';
import { parseDrawingGeometry } from '../drawingml/drawing-geometry';
import type { DrawingLine } from '../drawingml/types';
import { drawingParagraphText, parseDrawingRichTextBody } from '../drawingml/read-text-body';
import { buildXml } from '../xml/index';
import { lookupPresetShape } from '../geometry/preset-shape-evaluator';
import type { ShapeSpec } from './shape-model';
import { isElement, type XmlElement } from './xml';

export const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const WPS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function child(parent: XmlElement | undefined, ns: string, local: string): XmlElement | undefined {
	if (!parent) return undefined;
	for (const node of Array.from(parent.childNodes))
		if (isElement(node) && node.namespaceURI === ns && node.localName === local) return node;
	return undefined;
}
const elementsOf = (parent: XmlElement): XmlElement[] =>
	Array.from(parent.childNodes).filter(isElement);

/** The first `wps:wsp` below a graphic's data. */
export function shapeElement(graphicData: XmlElement | undefined): XmlElement | undefined {
	return graphicData?.getElementsByTagNameNS(WPS_NS, 'wsp')[0] as XmlElement | undefined;
}

/** Text of each paragraph of a shape's `wps:txbx`, or undefined without one. */
export function shapeParagraphs(wsp: XmlElement | undefined): string[] | undefined {
	const content = child(child(wsp, WPS_NS, 'txbx'), W_NS, 'txbxContent');
	if (!content) return undefined;
	return Array.from(content.getElementsByTagNameNS(W_NS, 'p')).map((paragraph) =>
		Array.from(paragraph.getElementsByTagNameNS(W_NS, 't'))
			.map((t) => t.textContent ?? '')
			.join(''),
	);
}

/**
 * Whether the text is plain, as this editor writes it: centred paragraphs of runs that set at most
 * one colour, the same on every run (or none on any). That colour is `color`. Anything else (bold,
 * sizes, borders, alignment, mixed colours) would be lost when the text is rewritten, so such text
 * stays read-only and its XML is kept.
 */
function plainText(wsp: XmlElement): { plain: boolean; color?: string } {
	const content = child(child(wsp, WPS_NS, 'txbx'), W_NS, 'txbxContent');
	if (!content) return { plain: true };
	const only = (node: XmlElement | undefined, allowed: string[]) =>
		!node ||
		elementsOf(node).every(
			(item) => item.namespaceURI === W_NS && allowed.includes(item.localName),
		);
	const centred = (props: XmlElement | undefined) => {
		const items = props ? elementsOf(props) : [];
		return (
			items.length === 1 &&
			items[0]!.namespaceURI === W_NS &&
			items[0]!.localName === 'jc' &&
			items[0]!.getAttributeNS(W_NS, 'val') === 'center'
		);
	};
	const colors = new Set<string>();
	const plain =
		only(content, ['p']) &&
		Array.from(content.getElementsByTagNameNS(W_NS, 'p')).every(
			(paragraph) =>
				only(paragraph, ['pPr', 'r']) &&
				centred(child(paragraph, W_NS, 'pPr')) &&
				Array.from(paragraph.getElementsByTagNameNS(W_NS, 'r')).every((run) => {
					const props = child(run, W_NS, 'rPr');
					const color = child(props, W_NS, 'color');
					const value = color?.getAttributeNS(W_NS, 'val') ?? '';
					if (color && (color.attributes.length !== 1 || !/^[0-9a-f]{6}$/i.test(value)))
						return false;
					colors.add(value.toUpperCase());
					return only(run, ['rPr', 't']) && only(props, ['color']);
				}),
		);
	const [color, ...others] = [...colors];
	if (!plain || others.length) return { plain: false };
	return color ? { plain, color } : { plain };
}

const LINE_CHILDREN = new Set([
	'solidFill',
	'noFill',
	'prstDash',
	'round',
	'miter',
	'bevel',
	'headEnd',
	'tailEnd',
]);
const FILLS = new Set(['solidFill', 'noFill']);

/** Whether an `a:extLst` only remembers what is not shown: the fill or line a shape had before it had none. */
const isHiddenOnly = (list: XmlElement): boolean =>
	elementsOf(list).every((ext) =>
		elementsOf(ext).every(({ localName }) => localName.startsWith('hidden')),
	);

/** Whether `spPr` holds only what the shape model writes: transform, preset, a plain fill and outline. */
function spPrIsSimple(spPr: XmlElement, withoutHidden = false): boolean {
	return elementsOf(spPr).every((item) => {
		if (item.namespaceURI !== A_NS) return false;
		if (item.localName === 'xfrm' || item.localName === 'prstGeom' || item.localName === 'custGeom')
			return true;
		if (FILLS.has(item.localName)) return true;
		if (item.localName === 'extLst') return withoutHidden && isHiddenOnly(item);
		if (item.localName !== 'ln') return false;
		return elementsOf(item).every(
			(part) => part.namespaceURI === A_NS && LINE_CHILDREN.has(part.localName),
		);
	});
}

function transform(spPr: XmlElement): Pick<ShapeSpec, 'rotation' | 'flipH' | 'flipV'> {
	const xfrm = child(spPr, A_NS, 'xfrm');
	const result: Pick<ShapeSpec, 'rotation' | 'flipH' | 'flipV'> = {};
	const rot = Number(xfrm?.getAttribute('rot'));
	if (Number.isFinite(rot) && rot !== 0) result.rotation = Math.round((rot / 60000) * 100) / 100;
	if (xfrm?.getAttribute('flipH') === '1') result.flipH = true;
	if (xfrm?.getAttribute('flipV') === '1') result.flipV = true;
	return result;
}

/** Whether a `wps:wsp` is a text box (`wps:cNvSpPr/@txBox="1"`), which Word edits as a text box. */
export function isTextBoxShape(graphicData: XmlElement | undefined): boolean {
	return child(shapeElement(graphicData), WPS_NS, 'cNvSpPr')?.getAttribute('txBox') === '1';
}

/** Reads WordprocessingML shapes and read-only DrawingML shapes in a locked canvas. */
export function parseShapeElement(
	wsp: XmlElement | undefined,
	textBox = false,
): ShapeSpec | undefined {
	if (!wsp) return undefined;
	const drawingShape = wsp.namespaceURI === A_NS;
	const ns = drawingShape ? A_NS : WPS_NS;
	const spPr = child(wsp, ns, 'spPr');
	if (!spPr) return undefined;
	const custom = child(spPr, A_NS, 'custGeom');
	const geometry = parseDrawingGeometry(spPr);
	if (geometry.issue || (!custom && !lookupPresetShape(geometry.geometry))) return undefined;
	const style = child(wsp, ns, 'style');
	const parsedFill = parseDrawingFill(spPr);
	const ln = child(spPr, A_NS, 'ln');
	// What the shape does not set itself comes from its style; without one there is none.
	const fillRefNode = child(style, A_NS, 'fillRef');
	const fill =
		parsedFill ??
		(fillRefNode && fillRefNode.getAttribute('idx') !== '0'
			? undefined
			: { kind: 'none' as const });
	const fillRefIndex = Number(fillRefNode?.getAttribute('idx'));
	const fillRefColor = parseDrawingColorIn(fillRefNode);
	const fillRef =
		!parsedFill && Number.isSafeInteger(fillRefIndex) && fillRefIndex > 0
			? { index: fillRefIndex, ...(fillRefColor && { color: fillRefColor }) }
			: undefined;
	const parsedLine: DrawingLine | undefined = ln ? parseDrawingLine(ln) : undefined;
	const lineRefNode = child(style, A_NS, 'lnRef');
	const lineRefIndex = Number(lineRefNode?.getAttribute('idx'));
	const lineRefColor = parseDrawingColorIn(lineRefNode);
	const lineRef =
		Number.isSafeInteger(lineRefIndex) && lineRefIndex > 0
			? { index: lineRefIndex, ...(lineRefColor && { color: lineRefColor }) }
			: undefined;
	const line: DrawingLine | undefined =
		parsedLine?.fill || lineRef ? parsedLine : { ...parsedLine, fill: { kind: 'none' } };
	const effects = parseDrawingEffects(child(spPr, A_NS, 'effectLst'));
	const effect = child(style, A_NS, 'effectRef');
	const effectIndex = Number(effect?.getAttribute('idx'));
	const effectColor = parseDrawingColorIn(effect);
	const effectRef =
		!child(spPr, A_NS, 'effectDag') && Number.isSafeInteger(effectIndex) && effectIndex > 0
			? { index: effectIndex, ...(effectColor && { color: effectColor }) }
			: undefined;
	const fontColor = parseDrawingColorIn(child(style, A_NS, 'fontRef'));
	const text = drawingShape
		? parseDrawingRichTextBody(child(wsp, A_NS, 'txBody'))?.paragraphs.map(drawingParagraphText)
		: textBox
			? undefined
			: shapeParagraphs(wsp);
	const simple = !drawingShape && !textBox && spPrIsSimple(spPr);
	const plain = simple ? plainText(wsp) : { plain: false };
	return {
		preset: geometry.geometry,
		...(custom ? { customGeometryXml: buildXml(custom) } : {}),
		...(geometry.adjustments && Object.keys(geometry.adjustments).length
			? { adjustments: geometry.adjustments }
			: {}),
		...(fill && fill.kind !== 'unsupported' ? { fill } : {}),
		...(fillRef ? { fillRef } : {}),
		...(line ? { line } : {}),
		...(lineRef ? { lineRef } : {}),
		...(effects ? { effects } : {}),
		...(effectRef ? { effectRef } : {}),
		...(fontColor ? { fontColor } : {}),
		...(text ? { text } : {}),
		...(plain.plain && plain.color ? { textColor: plain.color } : {}),
		...transform(spPr),
		editable: simple,
		...(textBox ? { textBoxFrame: !drawingShape && spPrIsSimple(spPr, true) } : {}),
		textEditable: plain.plain,
	};
}

/**
 * The shape in a `wps:wsp`, or undefined when it has no preset geometry the editor can draw. A text
 * box (`txBox="1"`) is read as its frame only: it is drawn like any shape, but its text, size and
 * outline are edited as a text box, so the shape model leaves it alone (`editable: false`). Editing
 * a shape Word wrote with a VML fallback (`mc:AlternateContent`) replaces the pair with the modern
 * drawing alone.
 */
export function parseShape(graphicData: XmlElement | undefined): ShapeSpec | undefined {
	return parseShapeElement(shapeElement(graphicData), isTextBoxShape(graphicData));
}
