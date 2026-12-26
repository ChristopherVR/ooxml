import type { VisioShape } from 'ooxml-core/visio';
import { svgElement } from './render-svg';

let clipId = 0;

/**
 * Cut `picture` to the outline the shape names for it (`pictureClip`), or else to the shape's
 * frame. The clip sits on an untransformed wrapper, so it stays in the shape's own coordinates
 * whatever the placement of the picture is.
 */
export function clipPicture(
	shape: VisioShape,
	picture: SVGElement,
	prefix: string,
	...definitions: SVGElement[]
): SVGGElement {
	const group = svgElement('g'),
		defs = svgElement('defs'),
		clip = svgElement('clipPath'),
		cropped = svgElement('g');
	clip.id = `${prefix}-${++clipId}`;
	clip.setAttribute('clipPathUnits', 'userSpaceOnUse');
	if (shape.pictureClip === undefined) {
		const frame = svgElement('rect');
		frame.setAttribute('width', String(shape.width));
		frame.setAttribute('height', String(shape.height));
		clip.append(frame);
	} else {
		const outline = svgElement('path');
		outline.setAttribute('d', shape.pictureClip);
		outline.setAttribute('clip-rule', 'evenodd');
		clip.append(outline);
	}
	defs.append(clip, ...definitions);
	cropped.setAttribute('clip-path', `url(#${clip.id})`);
	cropped.append(picture);
	group.append(defs, cropped);
	return group;
}
