import {
	collect,
	coverParts,
	emptyCollected,
	emptyRaster,
	gaussianBlur,
} from 'ooxml-core/pdf/write';
import {
	composeVisioTransform,
	invertVisioTransform,
	readVisioTransform,
	VISIO_IDENTITY_TRANSFORM,
} from 'ooxml-core/visio/ui';

/** The opacity of a glow of `root` at a place in the space of `outer`, as the PDF writer paints it. */
export function glowCoverage(
	glow: Element,
	root: Element,
	outer = root,
): (x: number, y: number) => number {
	const blur = root.querySelector(`${glow.getAttribute('filter')!.slice(4, -1)} feGaussianBlur`)!;
	const sigma = Number(blur.getAttribute('stdDeviation'));
	const read = emptyCollected();
	const raster = collect(glow, [1, 0, 0, 1, 0, 0], read, 1)
		? emptyRaster(read.parts, 3 * sigma, 0)
		: undefined;
	if (!raster || !coverParts(raster, read.parts)) throw new Error('The writer paints no glow.');
	const { data, width, height, left, top, pixel } = raster;
	gaussianBlur(data, width, height, sigma / pixel);
	let world = VISIO_IDENTITY_TRANSFORM;
	for (let node: Element = glow; node !== outer; node = node.parentElement!)
		world = composeVisioTransform(readVisioTransform(node.getAttribute('transform')), world);
	const [a, b, c, d, e, f] = invertVisioTransform(world)!;
	return (x, y) => {
		const column = Math.floor((a * x + c * y + e - left) / pixel),
			row = Math.floor((b * x + d * y + f - top) / pixel);
		return column < 0 || row < 0 || column >= width || row >= height
			? 0
			: data[row * width + column]!;
	};
}
