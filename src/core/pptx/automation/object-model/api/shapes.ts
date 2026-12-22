/** Shapes of a slide, a layout or a master. */
import {
	createConnectorElement,
	createShapeElement,
	createTableElement,
	createTextElement,
} from '../../../core/builders/sdk/ElementFactory';
import { resolveXfrmEmu } from '../../../core/utils/xfrm-emu-resolution';
import type { PptxElement } from '../../../index';
import { EMU_PER_PIXEL } from '../../../../units';
import { pixelsToPoints, pointsToPixels } from '../../tools/point-units';
import { applyElementAltText, applyElementTitle } from '../../tools/style-tools';
import { invalid, notFound, unsupported } from '../errors';
import { adjustmentValues, setAdjustment } from '../model/adjustments';
import { GEOMETRIES } from '../model/geometry-names';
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
	tableElement,
	type ShapeModel,
	type ShapeOwner,
} from '../model/shapes';
import { replaceSpan } from '../model/text-ranges';
import type { DataOwner } from '../runtime/attached-data';
import { ClientObject } from '../runtime/client-object';
import type { DeckTransaction } from '../runtime/deck-transaction';
import { queueCall, queueItem, queueResult } from '../runtime/calls';
import type { ObjectMembers, PropertyMember } from '../runtime/object-types';
import type { ClientResult } from '../runtime/client-result';
import { ClientCollection } from '../runtime/collection';
import { EnumMap, booleanValue, indexValue, numberValue, textValue } from '../runtime/values';
import { TagCollection } from './attached';
import { Table, tableValues, type TableModel } from './tables';
import { ShapeFill, ShapeLineFormat } from './text';
import { TextFrame, textFrameOf } from './text-frame';

/** Adjust handles, by their zero-based position. */
export class Adjustments extends ClientObject {
	declare readonly count: number;

	static readonly members: ObjectMembers<PptxElement> = {
		properties: { count: { get: (element) => adjustmentValues(element).length } },
	};

	/** A length as a fraction of the shape, an angle in degrees. */
	get(index: number): ClientResult<number> {
		return queueResult<PptxElement, number>(this, 'get', [index], (element, args) => {
			const values = adjustmentValues(element);
			return values[indexValue(args[0], values.length)] ?? 0;
		});
	}

	override set(index: number | Record<string, unknown>, value?: number): void {
		queueCall<PptxElement>(this, 'set', [index, value], (element, args) =>
			setAdjustment(
				element,
				indexValue(args[0], adjustmentValues(element).length),
				numberValue(args[1], -21_000, 21_000),
			),
		);
	}
}

/** A model rounds what it loads to whole pixels, and keeps beside it what the file says exactly. */
const length = (key: 'x' | 'y' | 'width' | 'height', min?: number): PropertyMember<ShapeModel> => ({
	get: ({ element }) =>
		pixelsToPoints(
			resolveXfrmEmu(element[key], element[`${key}Emu`], EMU_PER_PIXEL) / EMU_PER_PIXEL,
		),
	set: ({ element }, value) => {
		element[key] = pointsToPixels(numberValue(value, min));
		// A move within the same pixel would otherwise be saved as no move at all.
		delete element[`${key}Emu`];
	},
});

const described = (element: PptxElement) => element as { altText?: string; title?: string };

export class Shape extends ClientObject {
	declare readonly id: string;
	declare name: string;
	/** A `ShapeType`. */
	declare readonly type: string;
	/** Points. */
	declare left: number;
	declare top: number;
	declare width: number;
	declare height: number;
	/** Degrees, clockwise. */
	declare rotation: number;
	declare visible: boolean;
	declare altTextDescription: string;
	declare altTextTitle: string;
	/** 0 at the bottom. */
	declare readonly zOrderPosition: number;
	declare readonly adjustments: Adjustments;
	declare readonly fill: ShapeFill;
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
			zOrderPosition: { get: ({ element, owner }) => shapesOf(owner).indexOf(element) },
		},
		navigation: {
			adjustments: { type: () => Adjustments, get: ({ element }) => element },
			fill: { type: () => ShapeFill, get: ({ element }) => shapeFill(shapeStyle(element)) },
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
				await transaction.forgetShapes(shape.owner.data, [shape.element]);
				removeShape(shape);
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

/** Where a new shape goes, in points. */
export interface ShapeAddOptions {
	left?: number;
	top?: number;
	width?: number;
	height?: number;
}

export interface TableAddOptions extends ShapeAddOptions {
	/** The text of every cell, by row. */
	values?: string[][];
}

const CONNECTORS = new EnumMap({ Straight: 'straight', Elbow: 'bent', Curve: 'curved' });

/** The options of an `add...` call. One this model does not know is refused, not dropped. */
function optionsOf(value: unknown, known: readonly string[]): Record<string, unknown> {
	if (value === undefined || value === null) return {};
	if (typeof value !== 'object' || Array.isArray(value))
		throw invalid('Expected an options object');
	const options = value as Record<string, unknown>;
	for (const name of Object.keys(options))
		if (!known.includes(name)) throw unsupported(`The option "${name}" is not supported`);
	return options;
}

const PLACE = ['left', 'top', 'width', 'height'] as const;

function placeOf(options: Record<string, unknown>) {
	const pixels = (name: (typeof PLACE)[number], min?: number) =>
		options[name] === undefined ? undefined : pointsToPixels(numberValue(options[name], min));
	const place = {
		x: pixels('left'),
		y: pixels('top'),
		width: pixels('width', 0),
		height: pixels('height', 0),
	};
	return Object.fromEntries(Object.entries(place).filter(([, value]) => value !== undefined)) as {
		x?: number;
		y?: number;
		width?: number;
		height?: number;
	};
}

const MAX_TABLE_SIDE = 1_000;
const MAX_TABLE_CELLS = 10_000;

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
			const [rows, columns] = [args[0], args[1]].map(
				(count) => indexValue(typeof count === 'number' ? count - 1 : count, MAX_TABLE_SIDE) + 1,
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
