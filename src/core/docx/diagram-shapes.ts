// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// A SmartArt drawing (the cached `dsp:drawing`, a generated one, or the approximate layout) as a
// Word drawing group: each diagram shape a group child drawn by the Word shape painter
// (`shape-svg.ts`), and each shape's text a text box child over its text rectangle, laid out by the
// page engine. Print Layout and the PDF export draw SmartArt through this, as they draw drawing
// groups, so the diagram's labels are real text. The diagram parts are never changed by it.
import { resolveDiagramDrawingStyles } from '../diagram/drawing-theme';
import { labelTurn } from '../geometry/turned-rect';
import type { DiagramDrawing, DiagramDrawingShape } from '../diagram/types';
import type { DrawingFill, DrawingLine } from '../drawingml/types';
import { diagramTextBoxContent, richTextBodyOf } from './diagram-text';
import type { GroupShapeChild, ShapeSpec } from './shape-model';
import type { ThemeCatalog } from './theme-model';
import { EMU_PER_PIXEL } from './units';

const NO_LINE: DrawingLine = { fill: { kind: 'none' }, widthEmu: 0 };

const px = (emu: number) => emu / EMU_PER_PIXEL;

/**
 * The fill the Word shape painter draws: a pattern as its foreground colour; a picture fill (picture
 * layouts) is left out, as the painter draws pictures only as pictures. None where nothing fills it.
 */
function paintedFill(fill: DrawingFill | undefined): DrawingFill {
	if (!fill || fill.kind === 'picture') return { kind: 'none' };
	if (fill.kind === 'pattern')
		return fill.foreground ? { kind: 'solid', color: fill.foreground } : { kind: 'none' };
	return fill;
}

/** Whether the diagram has a picture fill, which Print Layout and the PDF export leave out. */
export const diagramHasPictureFill = (drawing: DiagramDrawing): boolean =>
	drawing.shapes.some((shape) => shape.fill?.kind === 'picture');

function shapeChild(shape: DiagramDrawingShape): GroupShapeChild | undefined {
	const { frame } = shape;
	if (!(frame.width >= 0 && frame.height >= 0)) return undefined;
	const custom = shape.geometry === 'custom' || Boolean(shape.paths?.length);
	if (custom && !shape.paths?.length) return undefined;
	const fontColor = shape.style?.font?.color;
	const spec: ShapeSpec = {
		preset: custom ? 'rect' : shape.geometry,
		...(custom && shape.paths ? { vmlPaths: shape.paths } : {}),
		...(shape.adjustments ? { adjustments: shape.adjustments } : {}),
		// A diagram shape without a fill or outline of its own or from its style has none.
		fill: paintedFill(shape.fill),
		line: shape.line ?? NO_LINE,
		...(shape.effects ? { effects: shape.effects } : {}),
		...(fontColor ? { fontColor } : {}),
		...(shape.rotation ? { rotation: shape.rotation } : {}),
		...(shape.flipHorizontal ? { flipH: true } : {}),
		...(shape.flipVertical ? { flipV: true } : {}),
		editable: false,
		textEditable: false,
	};
	return {
		xPx: px(frame.x),
		yPx: px(frame.y),
		widthPx: px(frame.width),
		heightPx: px(frame.height),
		shape: spec,
	};
}

function textChild(
	shape: DiagramDrawingShape,
	idPrefix: string,
	theme: ThemeCatalog | undefined,
): GroupShapeChild | undefined {
	const body = shape.body ?? (shape.text ? richTextBodyOf(shape.text) : undefined);
	const content = diagramTextBoxContent(body, idPrefix, theme);
	if (!content) return undefined;
	const frame = shape.textFrame ?? shape.frame;
	const fontColor = shape.style?.font?.color;
	const rotation = labelTurn(shape.rotation, shape.textRotation);
	return {
		xPx: px(frame.x),
		yPx: px(frame.y),
		widthPx: px(frame.width),
		heightPx: px(frame.height),
		shape: {
			preset: 'rect',
			fill: { kind: 'none' },
			line: NO_LINE,
			...(rotation ? { rotation } : {}),
			...(fontColor ? { fontColor } : {}),
			editable: false,
			textEditable: false,
		},
		textBoxContent: content,
	};
}

/**
 * The drawing as a group shape the size of the diagram frame (`extentEmu`), with the theme's format
 * scheme applied to the shapes' style references. Undefined for a drawing with no shapes.
 * `idPrefix` names the text box paragraphs (unique per diagram in the document).
 */
export function diagramGroupShape(
	drawing: DiagramDrawing,
	extentEmu: { width: number; height: number },
	theme: ThemeCatalog | undefined,
	idPrefix: string,
): ShapeSpec | undefined {
	if (!drawing.shapes.length) return undefined;
	const styled = resolveDiagramDrawingStyles(drawing, theme?.formatScheme);
	const extent = drawing.extentEmu ?? extentEmu;
	const groupChildren: GroupShapeChild[] = [];
	styled.shapes.forEach((shape, index) => {
		const child = shapeChild(shape);
		if (child) groupChildren.push(child);
		const text = textChild(shape, `${idPrefix}s${index}-`, theme);
		if (text) groupChildren.push(text);
	});
	if (!groupChildren.length) return undefined;
	return {
		preset: 'rect',
		fill: { kind: 'none' },
		line: NO_LINE,
		groupChildren,
		groupExtent: {
			xPx: 0,
			yPx: 0,
			widthPx: Math.max(1 / EMU_PER_PIXEL, px(extent.width)),
			heightPx: Math.max(1 / EMU_PER_PIXEL, px(extent.height)),
		},
		editable: false,
		textEditable: false,
	};
}
