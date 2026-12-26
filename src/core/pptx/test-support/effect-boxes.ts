import { IDENTITY_AFFINE } from '../../geometry/affine';
import { exportDeckSvg } from '../converter/deck-svg';
import { svgInkBounds, type SvgBox } from '../converter/svg-ink-bounds';
import { PptxHandler } from '../index';

/**
 * The box in points around each top-level object of a deck's SVG, sharp shadows and reflections
 * included, by slide.
 */
export async function effectBoxes(file: Uint8Array): Promise<(SvgBox | undefined)[][]> {
	const data = await new PptxHandler().load(file.slice().buffer);
	const { svgs } = await exportDeckSvg(data);
	return svgs.map((svg) => {
		const copies = new Map(
			[...svg.matchAll(/<g id="(fx_[\w-]+)">/gu)].map((found) => [
				found[1],
				innerGroup(svg, found.index),
			]),
		);
		// References are followed, and the reflections count like everything else that is painted.
		const flat = svg
			.replace(/<use href="#(fx_[\w-]+)"\/>/gu, (_, id: string) => copies.get(id) ?? '')
			.replaceAll(' data-reflection=""', '');
		const body = flat.slice(flat.indexOf('</defs>') + 7);
		const boxes: (SvgBox | undefined)[] = [];
		for (let at = body.indexOf('<g'); at >= 0;) {
			const group = innerGroup(body, at);
			const box = svgInkBounds(group, IDENTITY_AFFINE);
			boxes.push(
				box && {
					x: box.x * 0.75,
					y: box.y * 0.75,
					width: box.width * 0.75,
					height: box.height * 0.75,
				},
			);
			at = body.indexOf('<g', at + group.length);
		}
		return boxes;
	});
}

/** The `<g>` that starts at `start`, to its own end. */
function innerGroup(markup: string, start: number): string {
	const tag = /<(\/?)g\b[^>]*?(\/?)>/gu;
	tag.lastIndex = start;
	let depth = 0;
	for (let found = tag.exec(markup); found; found = tag.exec(markup)) {
		if (!found[2]) depth += found[1] ? -1 : 1;
		if (depth === 0) return markup.slice(start, tag.lastIndex);
	}
	return '';
}
