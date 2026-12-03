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

/** Project SmartArt into the worksheet shape painter without changing the diagram's source model. */
export function smartArtSvg(
	object: SmartArtObject,
	box: PixelBox,
	anchor: PixelBox,
	theme: ThemePalette | undefined,
	textAscent?: NonNullable<Parameters<typeof shapeSvg>[3]>['textAscent'],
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
			scale: box.h / anchor.h,
			...(textAscent && { textAscent }),
		}),
		notes,
	};
}
