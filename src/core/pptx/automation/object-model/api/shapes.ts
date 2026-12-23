/** Shapes of a slide, a layout or a master. */
import {
	createConnectorElement,
	createShapeElement,
	createTableElement,
	createTextElement,
} from '../../../core/builders/sdk/ElementFactory';
import type { PptxElement } from '../../../index';
import { MAX_TABLE_CELLS, MAX_TABLE_SIDE } from '../../../editor/render/table-split';
import { MAX_GROUP_MEMBERS } from '../../tools/group-rules';
import { pixelsToPoints, pointsToPixels } from '../../tools/point-units';
import { applyElementAltText, applyElementTitle } from '../../tools/style-tools';
import { PowerPointApiError, invalid, notFound } from '../errors';
import {
	PLACE,
	optionsOf,
	placeOf,
	type ShapeAddOptions,
	type TableAddOptions,
} from '../model/add-options';
import { GEOMETRIES } from '../model/geometry-names';
import { groupOf, groupShapes, lengthOf, setLength } from '../model/groups';
import { shapeFill } from '../model/paint';
import {
	findShape,
	insertShape,
	removeShape,
	restackShape,
	shapeId,
	shapeStyle,
	shapeType,
	shapesOf,
	siblingsOf,
	tableElement,
	type ShapeModel,
	type ShapeOwner,
} from '../model/shapes';
import type { TableModel } from '../model/tables';
import { replaceSpan } from '../model/text-ranges';
import type { DataOwner } from '../runtime/attached-data';
import { ClientObject } from '../runtime/client-object';
import type { DeckTransaction } from '../runtime/deck-transaction';
import { argumentModel, queueCall, queueItem } from '../runtime/calls';
import type { ObjectMembers, PropertyMember } from '../runtime/object-types';
import { ClientCollection } from '../runtime/collection';
import { EnumMap, booleanValue, countValue, numberValue, textValue } from '../runtime/values';
import { Adjustments } from './adjustments';
import { TagCollection } from './attached';
import { ShapeGroup } from './groups';
import { linkOfShape, type Hyperlink, type HyperlinkAddOptions } from './hyperlinks';
import { Table, tableValues } from './tables';
import { ShapeFill, ShapeLineFormat } from './text';
import { TextFrame, textFrameOf } from './text-frame';

const length = (key: 'x' | 'y' | 'width' | 'height', min?: number): PropertyMember<ShapeModel> => ({
	get: (shape) => pixelsToPoints(lengthOf(shape, key)),
	set: (shape, value) => setLength(shape, key, pointsToPixels(numberValue(value, min))),
});

const described = (element: PptxElement) => element as { altText?: string; title?: string };

export class Shape extends ClientObject {
	declare readonly id: string;
	declare name: string;
	/** A `ShapeType`. */
	declare readonly type: string;
	/** Points, from the edge of the slide, also in a group: before that is turned or flipped. */
	declare left: number;
	declare top: number;
	declare width: number;
	declare height: number;
	/** Degrees, clockwise. */
	declare rotation: number;
	declare visible: boolean;
	declare altTextDescription: string;
	declare altTextTitle: string;
	/** 0 at the bottom of its slide, or of its group. */
	declare readonly zOrderPosition: number;
	/** 0 when the shape is in no group, 1 in a group, more in groups of groups. */
	declare readonly level: number;
	declare readonly adjustments: Adjustments;
	declare readonly fill: ShapeFill;
	/** What a shape of the type `Group` holds. Fails for any other. */
	declare readonly group: ShapeGroup;
	/** The shape of the group this one is in. Fails when it is in none. */
	declare readonly parentGroup: Shape;
	declare readonly lineFormat: ShapeLineFormat;
	declare readonly tags: TagCollection;
	declare readonly textFrame: TextFrame;

	static readonly members: ObjectMembers<ShapeModel> = {
		properties: {
			id: { get: shapeId },
			name: {
				get: ({ element }) => element.name ?? '',
				set: ({ element }, value) => {
					element.name = textValue(value);
				},
			},
			type: { get: ({ element }) => shapeType(element) },
			left: length('x'),
			top: length('y'),
			width: length('width', 0),
			height: length('height', 0),
			rotation: {
				get: ({ element }) => element.rotation ?? 0,
				set: ({ element }, value) => {
					if (element.type === 'table') throw invalid('A table cannot be rotated');
					element.rotation = ((numberValue(value, -360_000, 360_000) % 360) + 360) % 360;
				},
			},
			visible: {
				get: ({ element }) => !element.hidden,
				set: ({ element }, value) => {
					element.hidden = !booleanValue(value);
				},
			},
			altTextDescription: {
				get: ({ element }) => described(element).altText ?? '',
				set: ({ element }, value) => applyElementAltText(element, textValue(value)),
			},
			altTextTitle: {
				get: ({ element }) => described(element).title ?? '',
				set: ({ element }, value) => applyElementTitle(element, textValue(value)),
			},
			zOrderPosition: { get: (shape) => siblingsOf(shape).indexOf(shape.element) },
			level: { get: ({ groups }) => groups.length },
		},
		navigation: {
			adjustments: { type: () => Adjustments, get: ({ element }) => element },
			fill: { type: () => ShapeFill, get: ({ element }) => shapeFill(shapeStyle(element)) },
			group: {
				type: () => ShapeGroup,
				get: (shape) => {
					groupOf(shape);
					return shape;
				},
			},
			parentGroup: {
				type: () => Shape,
				get: ({ owner, groups }): ShapeModel => {
					const element = groups.at(-1);
					if (!element)
						throw new PowerPointApiError('GeneralException', 'The shape is not in a group');
					return { element, owner, groups: groups.slice(0, -1) };
				},
			},
			lineFormat: { type: () => ShapeLineFormat, get: ({ element }) => shapeStyle(element) },
			tags: {
				type: () => TagCollection,
				get: ({ element, owner }): DataOwner => ({ ...owner.data, shapeId: element.shapeId ?? '' }),
			},
			textFrame: {
				type: () => TextFrame,
				get: (shape) => {
					const frame = textFrameOf(shape);
					if (!frame) throw invalid('The shape does not support text');
					return frame;
				},
			},
		},
	};

	/** Removes the shape. Nothing happens when it is gone already. */
	delete(): void {
		queueCall<ShapeModel>(
			this,
			'delete',
			[],
			async (shape, _args, transaction) => {
				await transaction.forgetShapes(shape.owner.data, removeShape(shape));
			},
			{ optional: true },
		);
	}

	/** `BringForward`, `BringToFront`, `SendBackward` or `SendToBack`. */
	setZOrder(position: string): void {
		queueCall<ShapeModel>(this, 'setZOrder', [position], (shape, args) =>
			restackShape(shape, args[0]),
		);
	}

	/** Makes the shape a link, in place of the one it has. */
	setHyperlink(options: HyperlinkAddOptions): Hyperlink {
		return linkOfShape(this, options);
	}

	getTable(): Table {
		return queueItem<ShapeModel, true, Table>(this, Table, 'getTable', [], {
			pick: ({ element }) => {
				tableElement(element);
				return true;
			},
			find: (shape): TableModel => ({ shape, element: tableElement(shape.element) }),
		});
	}

	getTextFrameOrNullObject(): TextFrame {
		return queueItem<ShapeModel, true, TextFrame>(this, TextFrame, 'getTextFrameOrNullObject', [], {
			pick: (shape) => (textFrameOf(shape) ? true : null),
			find: textFrameOf,
			orNull: true,
		});
	}
}

const CONNECTORS = new EnumMap({ Straight: 'straight', Elbow: 'bent', Curve: 'curved' });

export class ShapeCollection extends ClientCollection<Shape> {
	static readonly members: ObjectMembers<ShapeOwner> = {
		properties: {},
		collection: {
			type: () => Shape,
			keys: (owner) => shapesOf(owner).map((element) => element.shapeId ?? element.id),
			find: (owner, key) => findShape(owner, String(key)),
			missing: (id) => notFound(`There is no shape with the id "${id.slice(0, 100)}"`),
		},
	};

	/** Groups shapes of this collection, given as objects or as their ids. Returns the group. */
	addGroup(values: readonly (string | Shape)[]): Shape {
		return queueItem<ShapeOwner, string, Shape>(this, Shape, 'addGroup', [values], {
			pick: async (owner, [list], transaction) => {
				await transaction.edit();
				const members = await membersOf(owner, list, transaction);
				const id = await transaction.newShapeId(owner.data, shapesOf(owner));
				return groupShapes(owner, members, id);
			},
			find: findShape,
		});
	}

	/** Adds a shape of a `GeometricShapeType`. */
	addGeometricShape(geometricShapeType: string, options?: ShapeAddOptions): Shape {
		return addShape(this, 'addGeometricShape', [geometricShapeType, options], (args) => {
			const preset = GEOMETRIES.stored(args[0]);
			const place = placeOf(optionsOf(args[1], PLACE));
			return { element: createShapeElement(preset, place), name: String(args[0]) };
		});
	}

	addTextBox(text: string, options?: ShapeAddOptions): Shape {
		return addShape(this, 'addTextBox', [text, options], (args) => {
			if (typeof args[0] !== 'string') throw invalid('Expected the text as a string');
			const element = createTextElement('', placeOf(optionsOf(args[1], PLACE)));
			textValue(args[0].replaceAll('\v', ''));
			replaceSpan(element, undefined, args[0]);
			return { element, name: 'TextBox' };
		});
	}

	/** Adds a line of a `ConnectorType` (straight unless given). */
	addLine(connectorType?: string, options?: ShapeAddOptions): Shape {
		return addShape(this, 'addLine', [connectorType, options], (args) => {
			const type = args[0] === undefined ? 'straight' : CONNECTORS.stored(args[0]);
			const place = placeOf(optionsOf(args[1], PLACE));
			return {
				element: createConnectorElement({ type: type as 'straight' | 'bent' | 'curved', ...place }),
				name: 'Straight Connector',
			};
		});
	}

	addTable(rowCount: number, columnCount: number, options?: TableAddOptions): Shape {
		return addShape(this, 'addTable', [rowCount, columnCount, options], (args, transaction) => {
			const [rows, columns] = [args[0], args[1]].map((count) =>
				countValue(count, MAX_TABLE_SIDE),
			) as [number, number];
			if (rows * columns > MAX_TABLE_CELLS)
				throw invalid(`A table may have ${MAX_TABLE_CELLS} cells`);
			transaction.countCreatedCells(rows * columns);
			const options = optionsOf(args[2], [...PLACE, 'values']);
			const cells = tableValues(options['values'], rows, columns);
			const element = createTableElement(
				{ rows: cells.map((row) => ({ cells: row.map((text) => ({ text })) })) },
				placeOf(options),
			);
			return { element, name: 'Table' };
		});
	}
}

/** The shapes a script names, each once. They stand on the slide, not in a group. */
async function membersOf(
	owner: ShapeOwner,
	values: unknown,
	transaction: DeckTransaction,
): Promise<PptxElement[]> {
	if (!Array.isArray(values) || values.length > MAX_GROUP_MEMBERS)
		throw invalid(`Expected an array of up to ${MAX_GROUP_MEMBERS} shapes or their ids`);
	const members = new Set<PptxElement>();
	for (const value of values) {
		const shape =
			typeof value === 'string'
				? findShape(owner, value)
				: await argumentModel<ShapeModel>(value, Shape, transaction);
		if (!shape) throw notFound(`There is no shape with the id "${String(value).slice(0, 100)}"`);
		if (shape.groups.length > 0) throw invalid('A shape is in a group already');
		if (!shapesOf(owner).includes(shape.element)) throw invalid('A shape belongs to another slide');
		members.add(shape.element);
	}
	return [...members];
}

const addShape = (
	shapes: ShapeCollection,
	call: string,
	args: readonly unknown[],
	create: (args: unknown[], transaction: DeckTransaction) => { element: PptxElement; name: string },
) =>
	queueItem<ShapeOwner, string, Shape>(shapes, Shape, call, args, {
		pick: async (owner, values, transaction) => {
			await transaction.edit();
			const { element, name } = create(values, transaction);
			return insertShape(
				owner,
				element,
				name,
				await transaction.newShapeId(owner.data, shapesOf(owner)),
			);
		},
		find: findShape,
	});
