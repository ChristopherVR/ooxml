// A picture's 3-D on the editing surface and Print Layout pages: its bevel lit through the shared
// DrawingML bevel lighting filter and its turned camera through the shared camera transform, both
// measured against PowerPoint and reused here (`../pptx/render/visual-3d-*`).
import type { InlineImage } from 'ooxml-core/docx';
import { getBevelLightingFilterMarkup } from '../pptx/render/visual-3d-bevel-lighting';
import { getCameraTransform } from '../pptx/render/visual-3d-camera';

let serial = 0;

/** Draws `picture3d` on a picture frame `svg` of `width` x `height`: bevel and camera. */
export function applyPicture3d(
	svg: SVGSVGElement,
	picture3d: InlineImage['picture3d'],
	width: number,
	height: number,
): void {
	if (!picture3d) return;
	const doc = svg.ownerDocument;
	const bevel = getBevelLightingFilterMarkup(
		`docx-picture-${++serial}`,
		picture3d.shape,
		picture3d.scene,
	);
	if (bevel) {
		const parsed = new DOMParser().parseFromString(
			`<svg xmlns="http://www.w3.org/2000/svg">${bevel.filterMarkup}</svg>`,
			'image/svg+xml',
		).documentElement.firstElementChild;
		const ns = 'http://www.w3.org/2000/svg';
		const defs =
			svg.querySelector('defs') ??
			svg.insertBefore(doc.createElementNS(ns, 'defs'), svg.firstChild);
		if (parsed?.localName === 'filter') {
			defs.append(doc.importNode(parsed, true));
			const group = doc.createElementNS(ns, 'g');
			group.setAttribute('filter', `url(#${bevel.id})`);
			for (const node of Array.from(svg.childNodes)) if (node !== defs) group.append(node);
			svg.append(group);
		}
	}
	const camera = getCameraTransform(picture3d.scene, { width, height });
	const turns: string[] = [];
	if (camera.matrix3d) turns.push(camera.matrix3d);
	else if (!camera.cameraFlatFace)
		for (const [axis, degrees] of [
			['X', camera.rotateX],
			['Y', camera.rotateY],
			['Z', camera.rotateZ],
		] as const)
			if (degrees) turns.push(`rotate${axis}(${degrees}deg)`);
	if (!turns.length) return;
	if (camera.perspective) turns.unshift(`perspective(${camera.perspective})`);
	svg.style.transform = turns.join(' ');
	if (camera.transformOrigin) svg.style.transformOrigin = camera.transformOrigin;
}
