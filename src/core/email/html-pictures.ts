// The pictures and drawings of a mail body: sized by their attributes or CSS, in the line or in a
// box of their own beside the text.

import type { BoxState, TextState } from './computed-style';
import type { EmailInline } from './html-blocks';
import type { Builder } from './html-builder';
import { runStyle } from './html-flow-style';
import type { HtmlElement } from './html-tree';
import { decodeHtmlEntities } from '../text/html-tokens';

const round = (value: number) => Math.round(value * 100) / 100;
const px = (value: number | undefined) => (value ? round(value / 0.75) : undefined);

/** The width and height a picture's attributes or CSS give it, in pixels. */
function pictureSize(box: BoxState) {
	const width = box.width && 'pt' in box.width ? px(box.width.pt) : undefined;
	const height = px(box.height);
	return { ...(width && { width }), ...(height && { height }) };
}

/** An `<img>` element as an inline picture. */
export function image(node: HtmlElement, box: BoxState): EmailInline {
	const src = node.attrs.get('src') ?? '';
	const alt = node.attrs.get('alt');
	return { kind: 'image', src, ...(alt && { alt }), ...pictureSize(box) };
}

/** An `<svg>` element as an inline drawing. */
export function drawing(
	builder: Builder,
	node: HtmlElement,
	text: TextState,
	box: BoxState,
): EmailInline | undefined {
	const markup = node.markup;
	if (!markup) return undefined;
	const title = /<title>([^<]{1,500})</i.exec(markup)?.[1]?.trim();
	const alt = node.attrs.get('aria-label') ?? (title && decodeHtmlEntities(title));
	const view = (node.attrs.get('viewbox') ?? '')
		.trim()
		.split(/[\s,]+/)
		.map(Number);
	const ratio = view.length === 4 && view[2]! > 0 && view[3]! > 0 ? view[2]! / view[3]! : undefined;
	const percent = box.width && 'percent' in box.width ? box.width.percent : undefined;
	return {
		...runStyle(text, builder.context.base),
		kind: 'drawing',
		markup,
		size: text.size,
		...(alt && { alt }),
		...(ratio && Number.isFinite(ratio) && { ratio }),
		...(percent && { percent }),
		...pictureSize(box),
	};
}

/** A picture in the line, or in a box of its own beside the text when it floats. */
export function placePicture(
	builder: Builder,
	picture: EmailInline,
	text: TextState,
	box: BoxState,
): void {
	if (box.float) {
		const [top, right, bottom, left] = box.margin.map((side) =>
			typeof side === 'number' ? round(Math.min(Math.max(side, 0), 500)) : 0,
		) as [number, number, number, number];
		builder.float({
			kind: 'box',
			blocks: [{ kind: 'paragraph', inlines: [picture], indent: 0 }],
			style: {
				float: box.float,
				...(left && { marginLeft: left }),
				...(right && { marginRight: right }),
			},
			...(top && { spaceBefore: top }),
			...(bottom && { spaceAfter: bottom }),
		});
		return;
	}
	builder.emitSpace();
	builder.inline(picture, text);
}
