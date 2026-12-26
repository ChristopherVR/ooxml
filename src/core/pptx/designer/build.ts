/**
 * Turns a plan into the elements of a finished slide, and refuses it when the result would clip,
 * cover or over-crop something, leave the slide or be hard to read. Rules and a host's provider go
 * through the same checks.
 *
 * Elements keep their ids, text, links, alternative text and animations: only the frame, the crop,
 * the text columns and anchor, a smaller font size and an unreadable text colour change.
 *
 * @module pptx/designer/build
 */
import { resolveThemeColorRef } from '../core/color/theme-color-ref';
import type { PptxElement, ShapePptxElement } from '../core/types';
import { isTemplateElement } from '../core/utils/element-utils';
import {
	colorsBehind,
	hasPaintedText,
	isFullyOn,
	ownBackground,
	readableText,
	sharedArea,
} from './color';
import type { DesignPicture, SlideFacts } from './facts';
import { COLUMN_SPACING, isTextElement, textHeight } from './text';
import {
	DESIGN_DECORATION_NAME,
	type DesignBox,
	type DesignDecoration,
	type DesignPlacement,
	type DesignPlan,
} from './types';

/** The largest part of the visible picture an idea may crop away. */
export const MAX_CROP_LOSS = 0.35;
/** The largest part of a picture at the back that coloured areas may cover. */
const MAX_COVERED = 0.6;
const TEXT_SCALES = [1, 0.9, 0.8, 0.7, 0.6] as const;
/** Smallest title and text sizes an idea shrinks to: 24 and 14 pt, in px. */
const MIN_TITLE_SIZE = 32;
const MIN_TEXT_SIZE = 56 / 3;

export interface BuiltDesign {
	plan: DesignPlan;
	elements: PptxElement[];
	addedIds: string[];
	/** For ranking: the smallest text scale used and the largest crop. */
	textScale: number;
	cropLoss: number;
}

const isInside = (box: DesignBox, width: number, height: number): boolean =>
	[box.x, box.y, box.width, box.height].every(Number.isFinite) &&
	box.width >= 1 &&
	box.height >= 1 &&
	box.x >= -0.5 &&
	box.y >= -0.5 &&
	box.x + box.width <= width + 0.5 &&
	box.y + box.height <= height + 0.5;

function overlaps(a: DesignBox, b: DesignBox): boolean {
	return (
		Math.min(a.x + a.width, b.x + b.width) - Math.max(a.x, b.x) > 1 &&
		Math.min(a.y + a.height, b.y + b.height) - Math.max(a.y, b.y) > 1
	);
}

function place<T extends PptxElement>(element: T, { x, y, width, height }: DesignBox): T {
	return { ...element, x, y, width, height };
}

/** Width divided by height of the part of the picture that shows now. */
export function pictureAspect(picture: DesignPicture, facts: SlideFacts): number {
	const size = facts.input.pictureSize?.(picture);
	const { cropLeft = 0, cropTop = 0, cropRight = 0, cropBottom = 0 } = picture;
	const width = size ? size.width * (1 - cropLeft - cropRight) : picture.width;
	const height = size ? size.height * (1 - cropTop - cropBottom) : picture.height;
	return width > 0 && height > 0 ? width / height : 1;
}

/** Crop the picture's visible part around its middle so that it fills the box undistorted. */
function cropPicture(picture: DesignPicture, box: DesignBox, facts: SlideFacts) {
	const aspect = pictureAspect(picture, facts);
	const wanted = box.width / box.height;
	const keptX = Math.min(1, wanted / aspect);
	const keptY = Math.min(1, aspect / wanted);
	const { cropLeft = 0, cropTop = 0, cropRight = 0, cropBottom = 0 } = picture;
	const cutX = ((1 - cropLeft - cropRight) * (1 - keptX)) / 2;
	const cutY = ((1 - cropTop - cropBottom) * (1 - keptY)) / 2;
	return {
		loss: 1 - keptX * keptY,
		element: {
			...place(picture, box),
			...(cutX > 0 && { cropLeft: cropLeft + cutX, cropRight: cropRight + cutX }),
			...(cutY > 0 && { cropTop: cropTop + cutY, cropBottom: cropBottom + cutY }),
		},
	};
}

/** Centre the picture in the box at its own proportions. */
function fitPicture(picture: DesignPicture, box: DesignBox, facts: SlideFacts): DesignPicture {
	const aspect = pictureAspect(picture, facts);
	const width = Math.min(box.width, box.height * aspect);
	const height = width / aspect;
	return place(picture, {
		x: box.x + (box.width - width) / 2,
		y: box.y + (box.height - height) / 2,
		width,
		height,
	});
}

function scaleText(element: PptxElement, scale: number): PptxElement {
	if (scale === 1 || !isTextElement(element)) return element;
	// Whole points, as PowerPoint's own size list has them.
	const sized = (size: number): number => (Math.floor(size * scale * 0.75) * 4) / 3;
	const { textStyle, textSegments } = element;
	return {
		...element,
		textStyle: {
			...textStyle,
			...(textStyle?.fontSize && { fontSize: sized(textStyle.fontSize) }),
		},
		...(textSegments && {
			textSegments: textSegments.map((segment) =>
				segment.style.fontSize
					? { ...segment, style: { ...segment.style, fontSize: sized(segment.style.fontSize) } }
					: segment,
			),
		}),
	};
}

function smallestSize(element: PptxElement): number {
	if (!isTextElement(element)) return Infinity;
	const sizes = (element.textSegments ?? []).flatMap(({ style, text }) =>
		style.fontSize && text.trim() ? [style.fontSize] : [],
	);
	return Math.min(...(sizes.length > 0 ? sizes : [element.textStyle?.fontSize ?? 24]));
}

/** The text in its box, made smaller in steps when it needs to be; `undefined` when it cannot fit. */
function placeText(
	element: PptxElement,
	placement: DesignPlacement,
	isTitle: boolean,
): { element: PptxElement; scale: number } | undefined {
	const { columns, verticalAlign } = placement;
	const floor = isTitle ? MIN_TITLE_SIZE : MIN_TEXT_SIZE;
	const smallest = smallestSize(element);
	const scale = TEXT_SCALES.find((factor) => {
		if (factor < 1 && smallest * factor < floor) return false;
		const height = textHeight(element, { width: placement.width, columns, scale: factor });
		return height !== undefined && height <= placement.height;
	});
	if (scale === undefined || !isTextElement(element)) return undefined;
	const sized = place(scaleText(element, scale), placement);
	if (!isTextElement(sized)) return undefined;
	return {
		scale,
		element: {
			...sized,
			textStyle: {
				...sized.textStyle,
				...(columns !== undefined && { columnCount: columns, columnSpacing: COLUMN_SPACING }),
				...(verticalAlign && { vAlign: verticalAlign }),
				// Text that never wraps would run out of its new box.
				...(sized.textStyle?.textWrap === 'none' && { textWrap: 'square' as const }),
			},
		},
	};
}

function decorationShape(
	decoration: DesignDecoration,
	id: string,
	color: string,
): ShapePptxElement {
	return {
		...place({ type: 'shape', id, x: 0, y: 0, width: 0, height: 0 }, decoration),
		name: DESIGN_DECORATION_NAME,
		isDecorative: true,
		shapeType: decoration.shape,
		shapeStyle: {
			fillMode: 'solid',
			fillColor: color,
			fillColorRef: decoration.fill,
			strokeWidth: 0,
			strokeColor: 'transparent',
		},
	};
}

/** A table keeps its size: its rows and columns do not follow the frame. So does a diagram. */
function placeObject(element: PptxElement, box: DesignBox): PptxElement | undefined {
	if (element.type === 'chart') return place(element, box);
	if (element.width > box.width + 0.5 || element.height > box.height + 0.5) return undefined;
	const { width, height } = element;
	return place(element, {
		x: box.x + (box.width - width) / 2,
		y: box.y + (box.height - height) / 2,
		width,
		height,
	});
}

/** Build the slide of `plan`, or `undefined` when it breaks one of the rules above. */
export function buildDesign(facts: SlideFacts, plan: DesignPlan): BuiltDesign | undefined {
	const { input, title, body, pictures, object, fixed } = facts;
	const content = [title, body, object, ...pictures].filter((element) => element !== undefined);
	const known = new Map(content.map((element) => [element.id, element]));
	const placements = new Map(plan.place.map((placement) => [placement.elementId, placement]));
	if (placements.size !== plan.place.length) return undefined;
	// Whatever a plan leaves out would lie wherever it was, under or over the rest.
	if (known.size !== placements.size) return undefined;
	const decorations = plan.decorate ?? [];
	if (![...plan.place, ...decorations].every((box) => isInside(box, input.width, input.height))) {
		return undefined;
	}
	const built = new Map<string, PptxElement>();
	let textScale = 1;
	let cropLoss = 0;
	for (const [id, placement] of placements) {
		const element = known.get(id);
		if (!element) return undefined;
		if (element.type === 'image' || element.type === 'picture') {
			const crop = placement.isCropped ? cropPicture(element, placement, facts) : undefined;
			if (crop && (crop.loss > MAX_CROP_LOSS || element.locks?.noCrop)) return undefined;
			cropLoss = Math.max(cropLoss, crop?.loss ?? 0);
			built.set(id, crop?.element ?? fitPicture(element, placement, facts));
		} else if (placement.isBehind) {
			// Only a picture makes a background: anything else would be hidden.
			return undefined;
		} else if (element === object) {
			const placed = placeObject(element, placement);
			if (!placed) return undefined;
			built.set(id, placed);
		} else if (plan.smartArt?.elementId === id) {
			built.set(id, place(element, placement));
		} else {
			const placed = placeText(element, placement, element === title);
			if (!placed) return undefined;
			textScale = Math.min(textScale, placed.scale);
			built.set(id, placed.element);
		}
	}
	if (plan.smartArt && plan.smartArt.elementId !== body?.id) return undefined;

	// Content must not lie on other content, except on a picture drawn at the back. Text there
	// needs a coloured area under all of it: nothing is known about the picture's own colours.
	const front = [...built.values(), ...fixed];
	const backdrops = [...placements.values()].filter(({ isBehind }) => isBehind);
	for (const [index, box] of backdrops.entries()) {
		const covered = decorations.reduce((sum, area) => sum + sharedArea(box, area), 0);
		if (covered > box.width * box.height * MAX_COVERED) return undefined;
		if (backdrops.slice(index + 1).some((other) => overlaps(box, other))) return undefined;
	}
	const isBackdrop = ({ id }: PptxElement): boolean => placements.get(id)?.isBehind === true;
	for (const [index, element] of front.entries()) {
		if (isBackdrop(element)) continue;
		if (front.slice(index + 1).some((other) => !isBackdrop(other) && overlaps(element, other))) {
			return undefined;
		}
	}
	const underneath = [...(input.templateElements ?? []), ...facts.elements].filter(
		(element) => isTemplateElement(element) && !element.hidden && !element.placeholderType,
	);
	for (const element of front) {
		if (!isTextElement(element) || plan.smartArt?.elementId === element.id) continue;
		const own = ownBackground(element);
		if (own === 'own') continue;
		const isOnArea = decorations.some((area) => overlaps(area, element));
		if (isOnArea && (own === 'mixed' || hasPaintedText(element))) return undefined;
		if (!decorations.some((area) => isFullyOn(element, area))) {
			// The colours of what the layout draws are not known: text may only stay on it.
			const from = facts.elements.find(({ id }) => id === element.id);
			const onLayout = underneath.filter((shape) => overlaps(shape, element));
			if (onLayout.some((shape) => !from || !overlaps(shape, from))) return undefined;
			if (onLayout.length > 0 || own === 'mixed' || hasPaintedText(element)) {
				if (isOnArea || backdrops.some((box) => overlaps(box, element))) return undefined;
				continue;
			}
		}
		const behind = colorsBehind(element, decorations, input);
		const isOnPicture = backdrops.some((box) => overlaps(box, element));
		if (isOnPicture && !decorations.some((area) => isFullyOn(element, area))) return undefined;
		if (!behind) {
			if (isOnArea) return undefined;
			continue;
		}
		const readable = readableText(element, behind, input);
		if (!readable) return undefined;
		if (readable !== element) built.set(element.id, readable);
	}
	// A diagram, chart or table draws its own shapes, but its loose text expects the slide's colour.
	const diagram = built.get(plan.smartArt?.elementId ?? object?.id ?? '');
	if (diagram && [...decorations, ...backdrops].some((area) => overlaps(area, diagram))) {
		return undefined;
	}

	const shapes = decorations.map((decoration, index) => {
		const color = resolveThemeColorRef(decoration.fill, input.themeColorMap);
		return color && decorationShape(decoration, `design-${index + 1}`, color);
	});
	if (!shapes.every((shape) => shape !== undefined && shape !== '')) return undefined;
	const slide = facts.elements.map((element) => built.get(element.id) ?? element);
	return {
		plan,
		textScale,
		cropLoss,
		addedIds: shapes.map(({ id }) => id),
		elements: [
			...slide.filter(isTemplateElement),
			...slide.filter((element) => !isTemplateElement(element) && isBackdrop(element)),
			...shapes,
			...slide.filter((element) => !isTemplateElement(element) && !isBackdrop(element)),
		],
	};
}
