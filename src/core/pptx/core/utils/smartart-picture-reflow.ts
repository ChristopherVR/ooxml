import { previewDiagramLayout } from '../../../diagram/layout-preview';
import { resolveDiagramDrawingShape } from '../../../diagram/drawing-resolve';
import { resolveDrawingColor } from '../../../drawingml/drawing-color';
import { isObjectUrl } from '../../../opc/object-url';
import { isAllowedResourceUrl } from '../../../opc/safe-resource-url';
import { connectorGeometry, connectorLink } from './smartart-connector-lines';
import type { PptxSmartArtData, PptxSmartArtDrawingShape } from '../types';

/** Picture-bearing layouts use the same placeholder-aware engine as Word and Excel. */
export function reflowSmartArtPictures(
	data: PptxSmartArtData,
	width: number,
	height: number,
): PptxSmartArtDrawingShape[] | undefined {
	if (!data.pictureLayoutSource?.pictures?.length) return undefined;
	// A category switch deliberately drops the old definition. Never replay it as the new layout.
	if (data.layoutDirty && !data.layoutDefinition?.rawXmlText) return undefined;
	const source = {
		...data.pictureLayoutSource,
		...(data.layoutDefinition?.rawXmlText ? { layoutXml: data.layoutDefinition.rawXmlText } : {}),
	};
	const preview = previewDiagramLayout({
		extentEmu: { width: width * 9525, height: height * 9525 },
		nodes: data.nodes.map((node) => ({
			id: node.id,
			text: node.text,
			...(node.parentId !== undefined && { parentId: node.parentId }),
			...(node.nodeType === 'asst' ? { nodeType: 'asst' as const } : {}),
		})),
		source,
		minorFont: data.themeMinorFont,
		scheme: data.pictureScheme,
	});
	if (preview.mode !== 'interpreted' || !preview.drawing) return undefined;
	// Own-property reads, a schemeClr / image part named `constructor` is unknown.
	const schemeColor = (name: string): string | undefined =>
		data.pictureScheme && Object.hasOwn(data.pictureScheme, name)
			? data.pictureScheme[name]
			: undefined;
	const pictureUrls = data.pictureUrls ?? {};
	const pictureSizes = data.pictureSizes ?? {};
	return preview.drawing.shapes.map((shape) => {
		const view: PptxSmartArtDrawingShape = resolveDiagramDrawingShape(shape, {
			resolveColor: (color) => resolveDrawingColor(color, { scheme: schemeColor }),
		});
		const link = connectorLink(shape);
		if (link) {
			view.id = `sa-conn-${link.nodeId}`;
			view.connector = link;
			view.shapeType = 'custom';
			Object.assign(view, connectorGeometry(shape));
		}
		// A generated layout carries its caption on the flat `text` summary, not on a cached
		// `dsp:txBody`, so the resolved view has no text until it is copied over.
		if (view.text === undefined && shape.text?.text) {
			view.text = shape.text.text;
			const run = shape.text.paragraphs.flatMap((paragraph) => paragraph.runs)[0];
			if (run?.sizePt) view.fontSize = (run.sizePt * 96) / 72;
			if (run?.typeface) view.fontFamily = run.typeface;
			if (run?.bold !== undefined) view.fontWeight = run.bold ? 700 : 400;
			if (run?.italic !== undefined) view.fontStyle = run.italic ? 'italic' : 'normal';
			const color = run?.color
				? resolveDrawingColor(run.color, { scheme: schemeColor })
				: undefined;
			if (color) view.fontColor = color.hex;
			if (shape.text.anchor) view.textVerticalAnchor = shape.text.anchor;
		}
		if (shape.sourceStyleLabel) view.styleLabel = shape.sourceStyleLabel;
		if (shape.sourceNodeId) {
			view.id = `sa-interp-${shape.sourceNodeId}`;
			if (shape.sourceLayoutRole)
				view.presentation = { pointId: shape.sourceNodeId, role: shape.sourceLayoutRole };
		}
		if (view.pictureFill?.relId) {
			const { relId } = view.pictureFill;
			const part =
				source.pictureParts && Object.hasOwn(source.pictureParts, relId)
					? source.pictureParts[relId]
					: undefined;
			const url = part && Object.hasOwn(pictureUrls, part) ? pictureUrls[part] : undefined;
			// Pictures of a diagram's data are read from the package, never linked, so any other
			// address was put there by whoever wrote the model.
			if (isAllowedResourceUrl(url, { kind: 'image' }) || isObjectUrl(url)) {
				view.fillImageUrl = url;
			}
			if (part && Object.hasOwn(pictureSizes, part) && pictureSizes[part]) {
				view.fillImageWidth = pictureSizes[part].width;
				view.fillImageHeight = pictureSizes[part].height;
			}
		}
		return view;
	});
}
