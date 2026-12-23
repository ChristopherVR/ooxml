/** Links of shapes and of text. */
import {
	addShapeLink,
	addTextLink,
	findLink,
	linkKeys,
	removeLink,
	setLinkAddress,
	setLinkTip,
	type LinkKey,
	type LinkModel,
} from '../model/hyperlinks';
import { findShape, shapeId, type ShapeModel, type ShapeOwner } from '../model/shapes';
import { textLinks } from '../model/text-links';
import { invalid } from '../errors';
import { ClientObject } from '../runtime/client-object';
import { argumentModel, queueCall, queueItem } from '../runtime/calls';
import { IndexedCollection } from '../runtime/collection';
import type { ObjectMembers } from '../runtime/object-types';
import { Shape } from './shapes';
import { TextRange, spanOf, type RangeModel } from './text';

/** What a link opens. */
export interface HyperlinkAddOptions {
	/** A full address, such as `https://example.com` or `mailto:someone@example.com`. */
	address: string;
	/** The text shown when the pointer rests on the link. */
	screenTip?: string;
}

export class Hyperlink extends ClientObject {
	/** Empty for a link to a slide of the presentation. */
	declare address: string;
	declare screenTip: string;
	/** A `HyperlinkType`. */
	declare readonly type: string;

	static readonly members: ObjectMembers<LinkModel> = {
		properties: {
			address: { get: ({ link }) => link.address, set: setLinkAddress },
			screenTip: { get: ({ link }) => link.screenTip, set: setLinkTip },
			type: { get: ({ text }) => (text ? 'TextRange' : 'Shape') },
		},
	};

	/** Removes the link; the shape or text stays. Nothing happens when it is gone already. */
	delete(): void {
		queueCall<LinkModel>(this, 'delete', [], removeLink, { optional: true });
	}

	/** The shape that is the link, or a null object for a link of text. */
	getLinkedShapeOrNullObject(): Shape {
		return queueItem<LinkModel, string, Shape>(this, Shape, 'getLinkedShapeOrNullObject', [], {
			pick: ({ shape, text }) => (text ? null : shapeId(shape)),
			find: ({ shape }, id) => findShape(shape.owner, id),
			orNull: true,
		});
	}

	/** The text that is the link, or a null object for a link of a shape. */
	getLinkedTextRangeOrNullObject(): TextRange {
		return queueItem<LinkModel, { extent: RangeModel['extent'] }, TextRange>(
			this,
			TextRange,
			'getLinkedTextRangeOrNullObject',
			[],
			{
				pick: ({ text }) => (text ? { extent: { ...text.span } } : null),
				find: ({ shape, text }, key): RangeModel | null =>
					text
						? {
								shape,
								element: text.element,
								extent: key.extent,
								move: (extent) => {
									key.extent = extent;
								},
							}
						: null,
				orNull: true,
			},
		);
	}
}

/** The links in a range of text, those that reach out of it included. */
export class HyperlinkScopedCollection extends IndexedCollection<Hyperlink> {
	static readonly members: ObjectMembers<RangeModel> = {
		properties: {},
		collection: {
			type: () => Hyperlink,
			keys: (range): LinkKey[] => {
				const { start, end } = spanOf(range);
				return textLinks(range.element)
					.filter(({ span }) => span.start < end && span.end > start)
					.map(({ span }) => ({ shapeId: shapeId(range.shape), start: span.start }));
			},
			find: ({ shape }, key) => findLink(shape.owner, key as LinkKey),
		},
	};
}

/** The links of a slide: those of each shape, then those in its text. Links in tables are left out. */
export class HyperlinkCollection extends IndexedCollection<Hyperlink> {
	static readonly members: ObjectMembers<ShapeOwner> = {
		properties: {},
		collection: {
			type: () => Hyperlink,
			keys: linkKeys,
			find: (owner, key) => findLink(owner, key as LinkKey),
		},
	};

	/** Links a shape or a range of text of the slide, in place of the links it has. */
	add(target: TextRange | Shape, options: HyperlinkAddOptions): Hyperlink {
		return queueItem<ShapeOwner, LinkKey, Hyperlink>(this, Hyperlink, 'add', [target, options], {
			pick: async ({ slide }, [value, given], transaction) => {
				await transaction.edit();
				if (value instanceof Shape) {
					const shape = await argumentModel<ShapeModel>(value, Shape, transaction);
					checkSlide(shape, slide);
					return addShapeLink(shape, given);
				}
				const range = await argumentModel<RangeModel>(value, TextRange, transaction);
				checkSlide(range.shape, slide);
				return addTextLink(range, spanOf(range), given);
			},
			find: findLink,
		});
	}
}

function checkSlide({ owner }: ShapeModel, slide: ShapeOwner['slide']): void {
	if (!slide || owner.slide !== slide) throw invalid('The shape or text is on another slide');
}

/** `Shape.setHyperlink`. */
export const linkOfShape = (shape: Shape, options: HyperlinkAddOptions): Hyperlink =>
	queueItem<ShapeModel, LinkKey, Hyperlink>(shape, Hyperlink, 'setHyperlink', [options], {
		pick: async (model, args, transaction) => {
			await transaction.edit();
			return addShapeLink(model, args[0]);
		},
		find: ({ owner }, key) => findLink(owner, key),
	});

/** `TextRange.setHyperlink`. */
export const linkOfText = (range: TextRange, options: HyperlinkAddOptions): Hyperlink =>
	queueItem<RangeModel, LinkKey, Hyperlink>(range, Hyperlink, 'setHyperlink', [options], {
		pick: async (model, args, transaction) => {
			await transaction.edit();
			return addTextLink(model, spanOf(model), args[0]);
		},
		find: ({ shape }, key) => findLink(shape.owner, key),
	});
