/** Groups of shapes. */
import { groupOf, ungroupShape } from '../model/groups';
import { checkMembers, findShape, shapeId, type ShapeModel } from '../model/shapes';
import { notFound } from '../errors';
import { ClientObject } from '../runtime/client-object';
import { queueCall } from '../runtime/calls';
import { ClientCollection } from '../runtime/collection';
import type { ObjectMembers } from '../runtime/object-types';
import { Shape } from './shapes';

/** The shapes in a group. A group among them is one shape. */
export class ShapeScopedCollection extends ClientCollection<Shape> {
	static readonly members: ObjectMembers<ShapeModel> = {
		properties: {},
		collection: {
			type: () => Shape,
			keys: (shape) => groupOf(shape).children.map((element) => shapeId({ element })),
			find: ({ owner }, key) => findShape(owner, String(key)),
			missing: (id) => notFound(`The group has no shape with the id "${id.slice(0, 100)}"`),
		},
	};
}

export class ShapeGroup extends ClientObject {
	/** The id of the group's shape. */
	declare readonly id: string;
	declare readonly shape: Shape;
	declare readonly shapes: ShapeScopedCollection;

	static readonly members: ObjectMembers<ShapeModel> = {
		properties: { id: { get: shapeId } },
		navigation: {
			shape: { type: () => Shape, get: (shape) => shape },
			shapes: {
				type: () => ShapeScopedCollection,
				get: (shape) => {
					checkMembers([groupOf(shape)]);
					return shape;
				},
			},
		},
	};

	/** Ends the group. Its shapes take its place, where they are seen now. */
	ungroup(): void {
		queueCall<ShapeModel>(this, 'ungroup', [], async (shape, _args, transaction) => {
			ungroupShape(shape);
			await transaction.forgetShapes(shape.owner.data, [{ ...groupOf(shape), children: [] }]);
		});
	}
}
