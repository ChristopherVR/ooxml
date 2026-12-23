import { defaultModel3DSceneXml, MODEL3D_URI, MODEL3D_REL } from '../../utils/model3d-writing';
/**
 * `metroBlob` source for 3D models. This project models a 3D model as its
 * own `p16:model3D` markup, which is not what PowerPoint writes, so the
 * package root cannot be lifted from the `.pptx` slide the way ink, SmartArt
 * and charts are. Instead it is synthesised from the element in PowerPoint's
 * own markup: a `p:graphicFrame` (renamed `p:E2oFrame`) carrying an
 * `am3d:model3d` graphic, the `.glb` bytes, and the poster as `am3d:raster`.
 *
 * Ground truth: PowerPoint 16.0's `Shapes.Add3DModel` output. Measured over
 * COM by writing from-scratch `.ppt` files with trimmed variants of it: the
 * shape reopens as `msoModel3D` (`Shape.Type` = 30) with `spPr` + `camera` +
 * `trans` + `objViewport`; dropping `objViewport` (with or without
 * `raster`) makes PowerPoint ignore the package. The camera/transform below
 * are PowerPoint's own defaults for a freshly inserted model (a model has no
 * view state in this project's element to carry over).
 *
 * @module ppt/writer/metro-blob-model3d
 */

import type { Model3DPptxElement } from '../../types';
import { parseDataUrlToBytes } from '../../utils/data-url-utils';
import { elementRectEmu } from './element-rect';
import type { MetroBlobInput } from './metro-blob-package';

const NS =
	'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ' +
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
	'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
	'xmlns:am3d="http://schemas.microsoft.com/office/drawing/2017/model3d"';
const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

function escapeAttr(value: string): string {
	return value.replace(/&/gu, '&amp;').replace(/"/gu, '&quot;').replace(/</gu, '&lt;');
}

/**
 * Build the `metroBlob` inputs for a 3D model, or `undefined` when its `.glb`
 * bytes are unavailable (`glbBytes` comes from the saved `.pptx` when the
 * element only carries a package path).
 */
export function buildModel3dMetroInput(
	element: Model3DPptxElement,
	glbBytes: Uint8Array | undefined,
): MetroBlobInput | undefined {
	const glb =
		glbBytes ?? (element.modelData ? parseDataUrlToBytes(element.modelData)?.bytes : undefined);
	if (!glb || glb.length === 0) {
		return undefined;
	}
	const poster = element.posterImage ? parseDataUrlToBytes(element.posterImage) : null;
	const posterExt =
		poster && /^(png|jpe?g)$/iu.test(poster.extension) ? poster.extension : undefined;
	const rect = elementRectEmu(element);
	const cx = Math.max(1, Math.round(rect.w));
	const cy = Math.max(1, Math.round(rect.h));
	const id = element.shapeId && /^\d+$/u.test(element.shapeId) ? element.shapeId : '2';
	const name = escapeAttr(element.name ?? '3D Model');
	const rootXml =
		`<p:E2oFrame ${NS}><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${name}"/>` +
		'<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
		`<p:xfrm><a:off x="${Math.round(rect.x)}" y="${Math.round(rect.y)}"/><a:ext cx="${cx}" cy="${cy}"/></p:xfrm>` +
		`<a:graphic><a:graphicData uri="${MODEL3D_URI}"><am3d:model3d r:embed="rId1">` +
		`<am3d:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
		`<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></am3d:spPr>${defaultModel3DSceneXml(posterExt ? 'rId2' : undefined, element.scene?.transform?.meterPerModelUnit)}</am3d:model3d></a:graphicData></a:graphic></p:E2oFrame>`;
	const parts = new Map<string, Uint8Array>([['drs/media/model3d1.glb', glb]]);
	const contentTypes = new Map<string, string>([['drs/media/model3d1.glb', 'model/gltf-binary']]);
	const rootRels = [
		{ id: 'rId1', type: MODEL3D_REL, target: 'media/model3d1.glb', external: false },
	];
	if (poster && posterExt) {
		const ext = posterExt.toLowerCase().startsWith('png') ? 'png' : 'jpeg';
		const path = `drs/media/image1.${ext === 'png' ? 'png' : 'jpg'}`;
		parts.set(path, poster.bytes);
		contentTypes.set(path, `image/${ext}`);
		rootRels.push({ id: 'rId2', type: IMAGE_REL, target: path.slice(4), external: false });
	}
	return { kind: 'graphicFrame', rootXml, shapeId: id, parts: { rootRels, parts, contentTypes } };
}
