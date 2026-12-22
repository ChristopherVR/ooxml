/** Shapes as a script sees them: found by id in the slide, layout or master that holds them. */
import type {
	PptxElement,
	PptxElementWithText,
	PptxSlide,
	PptxSlideLayout,
	PptxSlideMaster,
	ShapeStyle,
	TablePptxElement,
} from '../../../index';
import { hasTextProperties } from '../../../index';
import type { DataOwner } from '../runtime/attached-data';
import { ownElements } from '../runtime/shape-ids';
import { invalid } from '../errors';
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
}

const holder = ({ slide, layout, master }: ShapeOwner) => {
	const found = slide ?? layout ?? master;
	if (!found) throw invalid('The shapes belong to no slide');
	return found;
};

export const allElements = (owner: ShapeOwner): PptxElement[] => (holder(owner).elements ??= []);

export const shapesOf = (owner: ShapeOwner): PptxElement[] =>
	owner.slide ? ownElements(allElements(owner)) : allElements(owner);

export const shapeId = ({ element }: ShapeModel): string => element.shapeId ?? element.id;

export function findShape(owner: ShapeOwner, id: string): ShapeModel | null {
	const element = shapesOf(owner).find((candidate) => candidate.shapeId === id);
	return element ? { element, owner } : null;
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

export function removeShape({ element, owner }: ShapeModel): void {
	holder(owner).elements = allElements(owner).filter((candidate) => candidate !== element);
}

/** Moves a shape in the stacking order; elements a slide shows from its layout stay in place. */
export function restackShape({ element, owner }: ShapeModel, position: unknown): void {
	const own = shapesOf(owner);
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
	const others = allElements(owner).filter((candidate) => !own.includes(candidate));
	holder(owner).elements = [...others, ...own];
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
