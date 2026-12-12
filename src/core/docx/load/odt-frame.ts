import type { ParagraphFrame } from '../model-paragraph';
import { signedTwipsFromPixels, twipsFromPixels } from '../units';
import { ODF, attr, child, elements, lengthPx, type OdtStyles } from './odt-styles';

/** A Word frame is a group of paragraphs sharing one placement. Inline,
 * transformed and mixed-content boxes stay on the inline import path. */
export function odtTextFrame(node: Element, styles: OdtStyles) {
	const anchor = attr(node, ODF.text, 'anchor-type');
	if (
		(anchor !== 'page' && anchor !== 'paragraph') ||
		attr(node, ODF.draw, 'transform') ||
		child(node, ODF.draw, 'image')
	)
		return;
	const box = child(node, ODF.draw, 'text-box');
	const children = elements(box);
	if (
		!children.length ||
		children.some(
			(el) => el.namespaceURI !== ODF.text || (el.localName !== 'p' && el.localName !== 'h'),
		)
	)
		return;
	const graphics = styles.graphicProperties(node);
	const style = (key: string) => attr(graphics, ODF.style, key);
	const size = (key: string) => lengthPx(attr(node, ODF.svg, key));
	const width = size('width');
	if (!width || width < 0) return;
	const height = size('height');
	const minimum = lengthPx(attr(box, ODF.fo, 'min-height'));
	const wrap = style('wrap');
	const relative = (axis: string) => {
		const rel = style(`${axis}-rel`);
		if (rel === 'page-content') return 'margin';
		if (rel === 'page' || (!rel && anchor === 'page')) return 'page';
		return 'text';
	};
	const frame: ParagraphFrame = {
		widthTwips: twipsFromPixels(width),
		hAnchor: relative('horizontal'),
		vAnchor: relative('vertical'),
		wrap: wrap === 'run-through' ? 'none' : wrap === 'none' ? 'notBeside' : 'around',
	};
	if (minimum !== undefined && minimum > 0) {
		frame.heightTwips = twipsFromPixels(minimum);
		frame.heightRule = 'atLeast';
	} else if (height && height > 0) {
		frame.heightTwips = twipsFromPixels(height);
		frame.heightRule = style('auto-grow-height') === 'true' ? 'atLeast' : 'exact';
	}
	const x = style('horizontal-pos');
	const y = style('vertical-pos');
	if (x === 'left' || x === 'center' || x === 'right' || x === 'inside' || x === 'outside')
		frame.xAlign = x;
	else frame.xTwips = signedTwipsFromPixels(size('x') ?? 0);
	if (y === 'top' || y === 'bottom' || y === 'middle') frame.yAlign = y === 'middle' ? 'center' : y;
	else frame.yTwips = signedTwipsFromPixels(size('y') ?? 0);
	const margin = (side: string) =>
		lengthPx(attr(graphics, ODF.fo, `margin-${side}`)) ??
		lengthPx(attr(graphics, ODF.fo, 'margin')) ??
		0;
	frame.hSpaceTwips = twipsFromPixels(Math.max(0, margin('left'), margin('right')));
	frame.vSpaceTwips = twipsFromPixels(Math.max(0, margin('top'), margin('bottom')));
	return { children, frame };
}
