import type { VisioImage, VisioShape } from 'ooxml-core/visio';
import { hasVisioPictureFilter, visioPictureTone, type SolidParts } from 'ooxml-core/visio/ui';
import type { RenderResources } from './render-resources';
import { clipPicture } from './render-picture-clip';
import { picturePainter } from './picture-filter';
import { svgElement, uniqueId } from './render-svg';

/** The PDF export finds these filters by the start of their id. */
export const TONE_FILTER = 'visio-image-adjust';

/** Visio lights a picture after brightness, contrast and gamma, in sRGB. */
export function toneFilter(
	image: VisioImage,
	light?: SolidParts['pictureLight'],
): SVGFilterElement | undefined {
	const tone = visioPictureTone(image);
	if (!tone && !light) return undefined;
	const filter = svgElement('filter') as SVGFilterElement;
	filter.id = uniqueId(TONE_FILTER);
	filter.setAttribute('color-interpolation-filters', 'sRGB');
	const transfer = (attributes: (index: number) => Record<string, string | number>) => {
		const step = svgElement('feComponentTransfer');
		for (const [i, channel] of (['feFuncR', 'feFuncG', 'feFuncB'] as const).entries()) {
			const func = svgElement(channel);
			for (const [name, value] of Object.entries(attributes(i)))
				func.setAttribute(name, `${value}`);
			step.append(func);
		}
		filter.append(step);
	};
	if (tone) {
		const { slope, intercept, exponent } = tone;
		if (slope !== 1 || intercept !== 0) transfer(() => ({ type: 'linear', slope, intercept }));
		if (exponent !== 1) transfer(() => ({ type: 'gamma', amplitude: 1, exponent, offset: 0 }));
	}
	if (light)
		transfer((i) => ({ type: 'linear', slope: light.times[i]!, intercept: light.plus[i]! }));
	return filter;
}

/** What Visio 16 draws for a form control without a saved picture. */
function crossedBox({ width, height }: VisioShape): SVGGElement {
	const group = svgElement('g');
	const path = svgElement('path');
	path.setAttribute('d', `M0 0H${width}V${height}H0ZL${width} ${height}M0 ${height}L${width} 0`);
	path.setAttribute('fill', '#ffffff');
	path.setAttribute('stroke', '#000000');
	path.setAttribute('stroke-width', '0.005');
	group.append(path);
	return group;
}

/** An object without a usable preview remains selectable. The icon is display
 * only, so Picture Format and image export never treat it as a saved picture. */
function fileIcon(shape: VisioShape): SVGGElement | undefined {
	if (!shape.oleObject || shape.foreignVector || shape.embeddedObject) return undefined;
	const { format } = shape.oleObject;
	if (format === 'control') return crossedBox(shape);
	const group = svgElement('g');
	const scale = Math.min(shape.width, shape.height) / 96;
	group.setAttribute(
		'transform',
		`translate(${shape.width / 2} ${shape.height / 2}) scale(${scale} ${-scale}) translate(-48 -48)`,
	);
	const page = svgElement('path');
	page.setAttribute('d', 'M18 4H58L78 24V92H18Z M58 4V24H78');
	page.setAttribute('fill', '#ffffff');
	page.setAttribute('stroke', '#46566a');
	page.setAttribute('stroke-width', '3');
	const badge = svgElement('path');
	badge.setAttribute('d', 'M8 40H88V74H8Z');
	badge.setAttribute('fill', '#285580');
	const label = svgElement('text');
	label.setAttribute('x', '48');
	label.setAttribute('y', '63');
	label.setAttribute('text-anchor', 'middle');
	label.setAttribute('font-size', '18');
	label.setAttribute('fill', '#ffffff');
	label.textContent =
		format === 'macro-enabled' ? 'VBA' : format === 'other' ? 'FILE' : format.toUpperCase();
	group.append(page, badge, label);
	return group;
}

/** URLs are created only from bounded embedded raster bytes, never from document strings. */
export function renderImage(
	shape: VisioShape,
	resources: RenderResources,
	light?: SolidParts['pictureLight'],
): SVGGElement | undefined {
	if (!shape.image) return fileIcon(shape);
	let { image } = shape;
	// Worked out already, as after an edit elsewhere on the page.
	if (resources.hold && hasVisioPictureFilter(image))
		image = picturePainter()?.readyPicture(image, resources.hold) ?? image;
	const width = image.width ?? shape.width,
		height = image.height ?? shape.height;
	const url = resources.imageUrl(image, width, height);
	const node = resources.portable ? svgElement('use') : svgElement('image');
	const x = image.x ?? 0,
		y = image.y ?? 0;
	if (resources.portable) node.setAttributeNS('http://www.w3.org/1999/xlink', 'xlink:href', url);
	else node.setAttribute('href', url);
	node.setAttribute('width', String(width));
	node.setAttribute('height', String(height));
	node.setAttribute('transform', `translate(${x} ${y + height}) scale(1 -1)`);
	node.setAttribute('preserveAspectRatio', 'none');
	node.setAttribute('opacity', String((image.opacity ?? 1) * (light?.cover ?? 1)));
	if (hasVisioPictureFilter(image)) resources.unpainted.push([image, node]);
	const filter = toneFilter(image, light);
	if (filter) node.setAttribute('filter', `url(#${filter.id})`);
	return clipPicture(shape, node, 'visio-image-clip', ...(filter ? [filter] : []));
}
