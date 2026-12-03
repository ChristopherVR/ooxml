import {
	previewDiagramLayout,
	resolveDiagramDrawingStyles,
	type DiagramDrawingShape,
} from '../../diagram';
import { EMU_PER_PIXEL } from '../../units/constants';
import { drawingSchemeColors } from '../drawing-theme';
import type { PixelBox } from '../layout/anchors';
import { shapeSvg } from '../layout/shape-view';
import type { SmartArtObject, ThemePalette } from '../model';
import type { ShapeNode } from '../model-shapes';
import { CALC_PRINT_UNIT } from './calc-print';

function shapeNode(shape: DiagramDrawingShape): ShapeNode {
	const font = shape.style?.font;
	const shadow = shape.effects?.effects.find((effect) => effect.kind === 'outerShadow');
	return {
		kind: 'shape',
		geometry: shape.geometry,
		frame: shape.frame,
		...(shape.rotation ? { rotation: shape.rotation } : {}),
		...(shape.flipHorizontal ? { flipH: true } : {}),
		...(shape.flipVertical ? { flipV: true } : {}),
		...(shape.paths ? { paths: shape.paths } : {}),
		...(shape.adjustments ? { adjustments: shape.adjustments } : {}),
		...(shape.fill ? { fill: shape.fill } : {}),
		...(shape.line ? { line: shape.line } : {}),
		...(shadow ? { shadow } : {}),
		...(font
			? {
					style: {
						font: {
							...(font.fontIndex ? { idx: font.fontIndex } : {}),
							...(font.color ? { color: font.color } : {}),
						},
					},
				}
			: {}),
		...(shape.text ? { text: shape.text } : {}),
		...(shape.textFrame ? { textFrame: shape.textFrame } : {}),
	};
}

function calcSelectionBox(shapes: readonly DiagramDrawingShape[], anchor: PixelBox): PixelBox {
	let left = 0;
	let top = 0;
	let right = anchor.w;
	let bottom = anchor.h;
	for (const { frame, line } of shapes) {
		const halfLine = (line?.widthEmu ?? 0) / (2 * EMU_PER_PIXEL);
		left = Math.min(left, frame.x / EMU_PER_PIXEL - halfLine);
		top = Math.min(top, frame.y / EMU_PER_PIXEL - halfLine);
		right = Math.max(right, (frame.x + frame.width) / EMU_PER_PIXEL + halfLine);
		bottom = Math.max(bottom, (frame.y + frame.height) / EMU_PER_PIXEL + halfLine);
	}
	// The graphic exporter records an inclusive range in hundredths of a millimetre
	// and offsets the recorded drawing by half a device pixel.
	const pixelInset = Math.ceil(Math.round(1 / CALC_PRINT_UNIT) / 2) * CALC_PRINT_UNIT;
	const units = (value: number) => Math.round(value / CALC_PRINT_UNIT) * CALC_PRINT_UNIT;
	return {
		x: units(left + pixelInset),
		y: units(top + pixelInset),
		w: units(right - left + CALC_PRINT_UNIT),
		h: units(bottom - top + CALC_PRINT_UNIT),
	};
}

/** Project SmartArt into the worksheet shape painter without changing the diagram's source model. */
export function smartArtSvg(
	object: SmartArtObject,
	box: PixelBox,
	anchor: PixelBox,
	theme: ThemePalette | undefined,
	textAscent?: NonNullable<Parameters<typeof shapeSvg>[3]>['textAscent'],
	calcPrint = false,
): { markup?: string; notes: string[] } {
	const extentEmu = { width: anchor.w * EMU_PER_PIXEL, height: anchor.h * EMU_PER_PIXEL };
	const cached = object.diagram?.shapes.length ? object.diagram : undefined;
	const preview = !cached
		? previewDiagramLayout({
				extentEmu,
				nodes: object.nodes,
				layoutId: object.layoutId,
				family: object.layoutFamily,
				colorsId: object.colorsId,
				source: {
					...object.layoutSource,
					...(object.definitions?.layout ? { layoutXml: object.definitions.layout } : {}),
					...(object.definitions?.colors ? { colorsXml: object.definitions.colors } : {}),
					...(object.definitions?.quickStyle
						? { quickStyleXml: object.definitions.quickStyle }
						: {}),
				},
				scheme: drawingSchemeColors(theme),
				minorFont: theme?.minorFont,
				formatScheme: theme?.formatScheme,
			})
		: undefined;
	const drawing = cached ?? preview?.drawing;
	if (!drawing?.shapes.length) return { notes: [] };
	const diagram = resolveDiagramDrawingStyles(drawing, theme?.formatScheme);
	const frame = { x: 0, y: 0, ...(diagram.extentEmu ?? extentEmu) };
	// Fitting Calc's selection to the worksheet anchor scales the labels with the paths.
	const contentBox = calcPrint && cached ? calcSelectionBox(diagram.shapes, box) : undefined;
	if (contentBox) {
		frame.width = contentBox.w * EMU_PER_PIXEL;
		frame.height = contentBox.h * EMU_PER_PIXEL;
	}
	const notes: string[] = [];
	if (!cached || object.cacheGenerated) notes.push('A SmartArt graphic uses a regenerated layout.');
	if (diagram.scene3d || diagram.shapes.some((shape) => shape.has3d))
		notes.push('SmartArt 3-D effects were drawn flat.');
	if (diagram.shapes.some((shape) => shape.fill?.kind === 'picture'))
		notes.push('SmartArt picture fills were left out.');
	const group: ShapeNode = {
		kind: 'group',
		geometry: 'group',
		frame,
		childFrame: frame,
		children: diagram.shapes.map(shapeNode),
	};
	return {
		markup: shapeSvg(group, box.w, box.h, {
			theme,
			scale: contentBox ? 1 : box.h / anchor.h,
			...(contentBox && { contentBox, useParagraphSpacing: true }),
			...(textAscent && { textAscent }),
		}),
		notes,
	};
}
