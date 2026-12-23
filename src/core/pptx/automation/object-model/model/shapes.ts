/** Shapes as a script sees them: found by id in the slide, layout or master that holds them. */
import type {
	GroupPptxElement,
	PptxElement,
	PptxElementWithText,
	PptxSlide,
	PptxSlideLayout,
	PptxSlideMaster,
	ShapeStyle,
	TablePptxElement,
} from '../../../index';
import { hasTextProperties } from '../../../core/types/type-guards';
import type { DataOwner } from '../runtime/attached-data';
import { ownElements } from '../runtime/shape-ids';
import { PowerPointApiError, invalid } from '../errors';
import type { StyleHolder } from './paint';

export interface ShapeOwner {
	/** The slide key or part name its tags and custom XML hang on. */
	data: DataOwner;
	slide?: PptxSlide;
	layout?: PptxSlideLayout;
	master?: PptxSlideMaster;
}

export interface ShapeModel {
	element: PptxElement;
	owner: ShapeOwner;
	/** The groups the shape is in, the outermost first. */
	groups: readonly GroupPptxElement[];
}

const holder = ({ slide, layout, master }: ShapeOwner) => {
	const found = slide ?? layout ?? master;
	if (!found) throw invalid('The shapes belong to no slide');
	return found;
};

export const allElements = (owner: ShapeOwner): PptxElement[] => (holder(owner).elements ??= []);

export const shapesOf = (owner: ShapeOwner): PptxElement[] =>
	owner.slide ? ownElements(allElements(owner)) : allElements(owner);

export const shapeId = ({ element }: Pick<ShapeModel, 'element'>): string =>
	element.shapeId ?? element.id;

/**
 * Groups of the file whose size this batch changed. The file keeps the places of the members in
 * units of the group, so where they are now is known once it is saved.
 */
export const resizedGroups = new WeakSet<PptxElement>();

export function checkMembers(groups: readonly GroupPptxElement[]): void {
	if (groups.some((group) => resizedGroups.has(group)))
		throw new PowerPointApiError(
			'InvalidOperation',
			'The size of the group changed in this batch: sync before you use the shapes in it',
		);
}

/** Finds a shape, also inside groups. */
export function findShape(owner: ShapeOwner, id: string): ShapeModel | null {
	const search = (
		elements: readonly PptxElement[],
		groups: readonly GroupPptxElement[],
	): ShapeModel | null => {
		for (const element of elements) {
			if (element.shapeId === id) {
				checkMembers(groups);
				return { element, owner, groups };
			}
			const inside = element.type === 'group' && search(element.children, [...groups, element]);
			if (inside) return inside;
		}
		return null;
	};
	return search(shapesOf(owner), []);
}

/** The shapes a shape is stacked with: those of its group, or of its slide, layout or master. */
export const siblingsOf = ({ owner, groups }: ShapeModel): PptxElement[] =>
	groups.at(-1)?.children ?? shapesOf(owner);

/** Replaces them; for a slide, together with the elements it shows from its layout. */
export function setSiblings({ owner, groups }: ShapeModel, elements: PptxElement[]): void {
	const group = groups.at(-1);
	if (group) group.children = elements;
	else holder(owner).elements = elements;
}

/** Adds an element on top, with its new id and a numbered name. Returns the id. */
export function insertShape(
	owner: ShapeOwner,
	element: PptxElement,
	name: string,
	id: number,
): string {
	element.shapeId = String(id);
	element.name = `${name} ${id - 1}`;
	allElements(owner).push(element);
	return element.shapeId;
}

/** Removes a shape, and the groups that are empty without it. Returns what is gone. */
export function removeShape(shape: ShapeModel): PptxElement[] {
	const { element, owner, groups } = shape;
	const parent = groups.at(-1);
	const siblings = parent ? parent.children : allElements(owner);
	setSiblings(
		shape,
		siblings.filter((candidate) => candidate !== element),
	);
	return parent?.children.length === 0
		? [element, ...removeShape({ element: parent, owner, groups: groups.slice(0, -1) })]
		: [element];
}

/**
 * Moves a shape in the stacking order of its slide or group; elements a slide shows from its layout
 * stay in place.
 */
export function restackShape(shape: ShapeModel, position: unknown): void {
	const { element, owner, groups } = shape;
	const own = [...siblingsOf(shape)];
	const from = own.indexOf(element);
	const to =
		position === 'BringToFront'
			? own.length - 1
			: position === 'BringForward'
				? Math.min(own.length - 1, from + 1)
				: position === 'SendBackward'
					? Math.max(0, from - 1)
					: position === 'SendToBack'
						? 0
						: undefined;
	if (to === undefined)
		throw invalid('Expected one of BringForward, BringToFront, SendBackward, SendToBack');
	own.splice(from, 1);
	own.splice(to, 0, element);
	const others =
		groups.length > 0 ? [] : allElements(owner).filter((candidate) => !own.includes(candidate));
	setSiblings(shape, [...others, ...own]);
}

export function shapeType(element: PptxElement): string {
	if (element.placeholderType !== undefined) return 'Placeholder';
	switch (element.type) {
		case 'text':
			return 'TextBox';
		case 'shape':
			return (element.customGeometryPaths?.length ?? 0) > 0 ? 'Freeform' : 'GeometricShape';
		case 'connector':
			return 'Line';
		case 'image':
		case 'picture':
			return 'Image';
		case 'table':
			return 'Table';
		case 'group':
			return 'Group';
		case 'chart':
			return 'Chart';
		case 'smartArt':
			return 'SmartArt';
		case 'media':
			return 'Media';
		case 'ole':
			return 'Ole';
		case 'ink':
			return 'Ink';
		case 'model3d':
			return 'Model3D';
		default:
			return 'Unsupported';
	}
}

/** The shape's text body. Connectors and pictures have none. */
export function textElement(element: PptxElement): PptxElementWithText | null {
	return hasTextProperties(element) && element.type !== 'connector' ? element : null;
}

export function shapeStyle(element: PptxElement): StyleHolder<ShapeStyle> {
	if (!['text', 'shape', 'connector', 'image', 'picture'].includes(element.type))
		throw invalid('This kind of shape has no fill or line of its own');
	const styled = element as { shapeStyle?: ShapeStyle };
	return {
		get style() {
			return styled.shapeStyle ?? {};
		},
		edit: () => (styled.shapeStyle ??= {}),
	};
}

export function tableElement(element: PptxElement): TablePptxElement & {
	tableData: NonNullable<TablePptxElement['tableData']>;
} {
	if (element.type !== 'table' || !element.tableData) throw invalid('The shape is not a table');
	return element as ReturnType<typeof tableElement>;
}
