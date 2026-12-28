import { attribute, children } from './sheet';
import { fail } from './package-common';
import { cells, numeric, setCell } from './edit-geometry-cells';
import { replaceableCell } from './edit-geometry-admission';
import { recalculateVisioCells, type VisioCellKey } from './edit-recalculate';

/** Visio's stored neutral value for Brightness and Contrast (0%). */
export const VISIO_PICTURE_NEUTRAL = 0.5;
/** The Gamma values Visio paints; it holds a lower one to the first. */
export const VISIO_PICTURE_GAMMA = Object.freeze({ min: 1 / 32, max: 1000 });

/** The Image Properties cells of a picture, by the property that sets them. */
const CELLS = {
	brightness: 'Brightness',
	contrast: 'Contrast',
	gamma: 'Gamma',
	transparency: 'Transparency',
	blur: 'Blur',
	sharpen: 'Sharpen',
	denoise: 'Denoise',
} as const;
export type VisioPictureAdjustment = keyof typeof CELLS;
const ADJUSTMENTS = Object.keys(CELLS) as VisioPictureAdjustment[];

/**
 * Picture Format > Adjust: the Image Properties cells of a picture, each optional so a preset
 * changes one of them. Brightness and Contrast run from 0 to 1 with 0.5 neutral, Gamma is 1 when
 * neutral, and Transparency, Blur, Sharpen and Denoise run from 0 (off) to 1.
 */
export interface VisioPictureAdjustEdit extends Partial<Record<VisioPictureAdjustment, number>> {
	type: 'set-picture-adjust';
	pageId: string;
	shapeId: string;
}
/**
 * Picture Format > Crop: `square` crops the longer side equally so the picture is square;
 * `reset` restores the whole picture (the frame becomes the picture's own size).
 */
export interface VisioPictureCropEdit {
	type: 'crop-picture';
	pageId: string;
	shapeId: string;
	crop: 'square' | 'reset';
}
export interface VisioPictureCompressEdit {
	type: 'compress-picture';
	pageId: string;
	shapeId: string;
	/** Pixels per physical page inch at the uncropped picture's displayed size. */
	targetPpi: number;
}
export interface VisioPictureBalanceEdit {
	type: 'auto-balance-picture';
	pageId: string;
	shapeId: string;
}
export type VisioPictureEdit =
	| VisioPictureAdjustEdit
	| VisioPictureCropEdit
	| VisioPictureCompressEdit
	| VisioPictureBalanceEdit;

export const isVisioPictureEdit = (edit: { type: string }): edit is VisioPictureEdit =>
	edit.type === 'set-picture-adjust' ||
	edit.type === 'crop-picture' ||
	edit.type === 'compress-picture' ||
	edit.type === 'auto-balance-picture';

const adjustment = (key: VisioPictureAdjustment, value: unknown): number => {
	const { min, max } = key === 'gamma' ? VISIO_PICTURE_GAMMA : { min: 0, max: 1 };
	if (typeof value !== 'number' || !(value >= min && value <= max))
		fail('INVALID_EDIT', `The ${key} of a picture is a number from ${min} to ${max}.`);
	return value;
};

/** Copy and validate a picture edit; the picture itself is checked when the edit is applied. */
export function snapshotPictureEdit(edit: VisioPictureEdit): VisioPictureEdit {
	if (typeof edit.pageId !== 'string' || !edit.pageId || edit.pageId.length > 256)
		fail('INVALID_EDIT', 'Invalid edit target.');
	if (typeof edit.shapeId !== 'string' || !/^[1-9]\d{0,9}$/.test(edit.shapeId))
		fail('INVALID_EDIT', 'Picture shape IDs require canonical positive unsigned integers.');
	if (edit.type === 'auto-balance-picture')
		return { type: edit.type, pageId: edit.pageId, shapeId: edit.shapeId };
	if (edit.type === 'compress-picture') {
		if (!Number.isInteger(edit.targetPpi) || edit.targetPpi < 1 || edit.targetPpi > 2400)
			fail('INVALID_EDIT', 'Picture resolution must be a whole number from 1 to 2400 ppi.');
		return {
			type: edit.type,
			pageId: edit.pageId,
			shapeId: edit.shapeId,
			targetPpi: edit.targetPpi,
		};
	}
	if (edit.type === 'crop-picture') {
		if (edit.crop !== 'square' && edit.crop !== 'reset')
			fail('INVALID_EDIT', 'Unknown crop command.');
		return { type: edit.type, pageId: edit.pageId, shapeId: edit.shapeId, crop: edit.crop };
	}
	const set = ADJUSTMENTS.filter((key) => edit[key] !== undefined);
	if (!set.length) fail('INVALID_EDIT', 'A picture adjustment sets at least one value.');
	return {
		type: edit.type,
		pageId: edit.pageId,
		shapeId: edit.shapeId,
		...Object.fromEntries(set.map((key) => [key, adjustment(key, edit[key])])),
	};
}

function findShape(root: Element, shapeId: string): Element | undefined {
	return Array.from(root.getElementsByTagNameNS(root.namespaceURI, 'Shape')).find(
		(shape) => attribute(shape, 'ID') === shapeId,
	);
}

/** A picture is a Foreign shape whose ForeignData is an embedded bitmap or, for `types`, a metafile. */
export function pictureShape(
	root: Element,
	shapeId: string,
	types: readonly string[] = ['Bitmap'],
): Element {
	const shape = findShape(root, shapeId);
	const data = shape && children(shape, 'ForeignData')[0];
	if (!shape || !types.includes(attribute(data, 'ForeignType') ?? ''))
		fail('EDIT_TARGET_NOT_FOUND', 'A picture shape is required.');
	return shape;
}

/** Writes cells as Visio's own edits do: any formula gives way but `GUARD`, which refuses. */
function overwrite(
	shape: Element,
	values: Readonly<Record<string, readonly [value: number, formula?: string]>>,
): void {
	const local = cells(shape);
	for (const name of Object.keys(values)) replaceableCell(local.get(name));
	for (const [name, [value, formula]] of Object.entries(values))
		setCell(shape, name, value, formula);
}

/** A number as a formula holds it. */
const factor = (value: number): string => String(Number(value.toFixed(12))).toUpperCase();

/** Apply a picture edit to the page root. Returns the pages whose cells changed. */
export function applyPictureEdit(
	roots: ReadonlyMap<string, Element>,
	edit: VisioPictureAdjustEdit | VisioPictureCropEdit,
	check: () => void,
): readonly string[] {
	check();
	const root = roots.get(edit.pageId);
	if (!root) fail('EDIT_TARGET_NOT_FOUND', 'Page does not exist.');
	if (edit.type === 'set-picture-adjust') {
		const set = ADJUSTMENTS.filter((key) => edit[key] !== undefined);
		overwrite(
			pictureShape(root, edit.shapeId),
			Object.fromEntries(set.map((key) => [CELLS[key], [edit[key]!]])),
		);
		return [edit.pageId];
	}
	// Visio crops a metafile with the same cells (`picture-clipping-native.md`).
	const shape = pictureShape(root, edit.shapeId, ['Bitmap', 'EnhMetaFile', 'MetaFile']);
	if (numeric(cells(shape).get('LockCrop'), 0) !== 0)
		fail('EDIT_PROTECTED_CELL', 'The picture is protected against cropping.');
	if (numeric(cells(shape).get('Angle'), 0) !== 0)
		fail('UNSUPPORTED_GEOMETRY_EDIT', 'Crop needs an unrotated picture.');
	const width = numeric(cells(shape).get('Width'));
	const height = numeric(cells(shape).get('Height'));
	const imageWidth = numeric(cells(shape).get('ImgWidth'), width);
	const imageHeight = numeric(cells(shape).get('ImgHeight'), height);
	const offsetX = numeric(cells(shape).get('ImgOffsetX'), 0);
	const offsetY = numeric(cells(shape).get('ImgOffsetY'), 0);
	/** Where a point of the frame lies on the page: a flip turns the frame over its local pin. */
	const placed = (axis: 'X' | 'Y', at: number, size: number) => {
		const away = at - numeric(cells(shape).get(`LocPin${axis}`), size / 2);
		const flipped = numeric(cells(shape).get(`Flip${axis}`), 0) !== 0;
		return numeric(cells(shape).get(`Pin${axis}`)) + (flipped ? -away : away);
	};
	// The picture keeps its scale: the frame moves and shrinks while the picture stays put.
	const frame =
		edit.crop === 'reset'
			? {
					width: imageWidth,
					height: imageHeight,
					middleX: offsetX + imageWidth / 2,
					middleY: offsetY + imageHeight / 2,
					offsetX: 0,
					offsetY: 0,
				}
			: {
					width: width - 2 * Math.max(0, (width - height) / 2),
					height: height - 2 * Math.max(0, (height - width) / 2),
					middleX: width / 2,
					middleY: height / 2,
					offsetX: offsetX - Math.max(0, (width - height) / 2),
					offsetY: offsetY - Math.max(0, (height - width) / 2),
				};
	if (edit.crop === 'square' && width === height) return [];
	if (!(frame.width > 0 && frame.height > 0 && imageWidth && imageHeight))
		fail('UNSUPPORTED_GEOMETRY_EDIT', 'The picture has no size to crop.');
	// In the form Visio gives an imported picture (`Width*1`, `ImgWidth*0`), so that the picture still
	// follows its frame when the shape is resized.
	overwrite(shape, {
		Width: [frame.width],
		Height: [frame.height],
		LocPinX: [frame.width / 2, 'Width*0.5'],
		LocPinY: [frame.height / 2, 'Height*0.5'],
		PinX: [placed('X', frame.middleX, width)],
		PinY: [placed('Y', frame.middleY, height)],
		ImgWidth: [imageWidth, `Width*${factor(imageWidth / frame.width)}`],
		ImgHeight: [imageHeight, `Height*${factor(imageHeight / frame.height)}`],
		ImgOffsetX: [frame.offsetX, `ImgWidth*${factor(frame.offsetX / imageWidth)}`],
		ImgOffsetY: [frame.offsetY, `ImgHeight*${factor(frame.offsetY / imageHeight)}`],
	});
	const changed: VisioCellKey[] = [
		'Width',
		'Height',
		'PinX',
		'PinY',
		'LocPinX',
		'LocPinY',
		'ImgOffsetX',
		'ImgOffsetY',
		'ImgWidth',
		'ImgHeight',
	].map((cell) => ({ pageId: edit.pageId, shapeId: edit.shapeId, cell }));
	return [...new Set([edit.pageId, ...recalculateVisioCells(roots, changed, { check })])];
}
