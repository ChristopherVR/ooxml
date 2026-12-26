// What a drawing's shape, text box and picture hold, as an attribute that a co-author's editor can
// write anything into has it. The code that draws them takes them as the parser reads them, so whatever is
// something else is left out here: a colour without a value, a number that is none, text that is
// stretched line by line, a group in a group without end. All that the parser reads passes, and is
// the same object afterwards.
import { ARTISTIC_PRIMARY_ATTRIBUTE } from '../../drawingml/picture-artistic';
import { each, isObject, oneOf, text, when, type Reader } from '../data-readers';
import { MAX_TEXT_PATH_CHARS, MAX_TEXT_PATH_LINES } from '../shape-limits';
import type { GroupShapeChild } from '../shape-model';
import type { InlineImage } from '../inline-model';
import { parseXml } from '../xml';
import { SCENE_NUMBERS, SHAPE_NUMBERS } from './run-properties-data';

/** Lists and objects in one another: more than a file's groups make, and few enough for the stack. */
const MAX_DEPTH = 250;
/** Adjustments of a shape, and colour effects and strokes of a picture: far more than a file has. */
const MAX_ENTRIES = 1000;

const string = text(Infinity);
/**
 * A number that stays one when others are multiplied and divided by it; null is what a file's own
 * that is not finite is in JSON.
 */
const number = when(
	(value) =>
		value === null ||
		value === 0 ||
		(typeof value === 'number' && Math.abs(Math.log10(Math.abs(value))) < 90),
);
const numbers = (...names: readonly string[]) => each(names, number);

/** XML that can be parsed: the drawing code and the writers parse it again. */
export const markup: Reader = (value) => {
	try {
		return typeof value === 'string' && parseXml(value).documentElement ? value : undefined;
	} catch {
		return undefined;
	}
};

/** An object without the `fields` that do not hold what they may; nothing without a `needed` one. */
export const part =
	(fields: Readonly<Record<string, Reader>>, needed: readonly string[] = []): Reader =>
	(value) => {
		if (!isObject(value)) return undefined;
		let kept = value;
		for (const [key, read] of Object.entries(fields)) {
			if (!Object.hasOwn(value, key)) continue;
			const field = read(value[key]);
			if (field === value[key]) continue;
			if (kept === value) kept = { ...value };
			if (field === undefined) delete kept[key];
			else kept[key] = field;
		}
		return needed.some((key) => kept[key] === undefined) ? undefined : kept;
	};

/** An object with every one of `names`, each of which `read` takes. */
const all = (read: Reader, ...names: readonly string[]) => part(each(names, read), names);

/** A list without the items that are none. */
const items =
	(read: Reader): Reader =>
	(value) => {
		if (!Array.isArray(value)) return undefined;
		const kept = value.map((item) => read(item)).filter((item) => item !== undefined);
		return kept.length === value.length && kept.every((item, index) => item === value[index])
			? value
			: kept;
	};

/** The same for a list that is no longer than any is. */
const few = (read: Reader): Reader => {
	const list = items(read);
	return (value) => (Array.isArray(value) && value.length <= MAX_ENTRIES ? list(value) : undefined);
};

const color = part(
	{
		value: string,
		transforms: items(all(string, 'name', 'value')),
		fallback: string,
	},
	['value', 'transforms'],
);
const stops = items(part({ position: number, color }, ['position', 'color']));
const insets = all(number, 'l', 't', 'r', 'b');
/** An object that is nothing without its kind, and without the field that `needs` names for it. */
const ofKind =
	(fields: Readonly<Record<string, Reader>>, needs: ReadonlyMap<unknown, string>): Reader =>
	(value) =>
		part(fields, ['kind', needs.get(isObject(value) && value.kind) ?? 'kind'])(value);
const fill = ofKind(
	{ kind: string, color, stops, angle: number, fillToRect: insets },
	new Map([
		['solid', 'color'],
		['gradient', 'stops'],
	]),
);
const line = part({
	widthEmu: number,
	fill,
	dash: string,
	join: part({ kind: oneOf('round', 'bevel', 'miter') }, ['kind']),
});
const effect = part({
	sourceXml: markup,
	color,
	...numbers('blurRadiusEmu', 'distanceEmu', 'directionAngle', 'radiusEmu', 'scaleX', 'scaleY'),
	...numbers('skewXAngle', 'skewYAngle', 'startAlpha', 'startPosition', 'endAlpha', 'endPosition'),
});
const adjustments = when((value) => isObject(value) && Object.keys(value).length <= MAX_ENTRIES);

/** The numbers each command of a path is drawn with. */
const COMMANDS = new Map<unknown, readonly string[]>([
	['M', ['x', 'y']],
	['L', ['x', 'y']],
	['Q', ['x1', 'y1', 'x', 'y']],
	['C', ['x1', 'y1', 'x2', 'y2', 'x', 'y']],
	['A', ['wR', 'hR', 'startAngle', 'swingAngle']],
	['Z', []],
]);
const isCommand = (value: unknown) =>
	isObject(value) && !!COMMANDS.get(value.op)?.every((name) => number(value[name]) !== undefined);
const commands = when((value) => Array.isArray(value) && value.every(isCommand));

/** The text of legacy WordArt with the limits it is read with: each of its lines is measured. */
const textPathLines = when(
	(value) =>
		Array.isArray(value) &&
		value.length <= MAX_TEXT_PATH_LINES &&
		value.every((item) => typeof item === 'string') &&
		value.join('\n').length <= MAX_TEXT_PATH_CHARS,
);

const effects = part({ effects: items(effect) }, ['effects']);
/** What a picture's own pixels are changed by, in the order it is done. */
const pictureEffects = few(
	ofKind(
		{
			...each(['kind', 'name'], string),
			sourceXml: markup,
			...numbers('brightness', 'contrast', 'amount', 'radius'),
			unhandled: items(string),
			values: part(numbers('threshold', 'amount', 'hue', 'saturation', 'luminance', 'radiusEmu')),
			colors: items(color),
		},
		new Map([['alphaModFix', 'amount']]),
	),
);

const strokes = few(all(number, 'x1', 'y1', 'x2', 'y2'));
/** The image a picture's own was made from, and what was drawn into it. */
const layer = part(
	{
		...each(['partName', 'contentType'], string),
		removal: part(
			{
				...numbers('left', 'top', 'right', 'bottom'),
				...each(['foregroundMarks', 'backgroundMarks'], strokes),
			},
			['left', 'top', 'right', 'bottom'],
		),
		...numbers('sharpen', 'temperature', 'saturation'),
		artistic: part({ name: oneOf(...Object.keys(ARTISTIC_PRIMARY_ATTRIBUTE)), radius: number }, [
			'name',
		]),
	},
	['partName', 'contentType'],
);

const crop = part(numbers('cropLeft', 'cropTop', 'cropRight', 'cropBottom'));

const samples = when(
	(value) => Array.isArray(value) && value.every((item) => number(item) === item),
);
const ink = part(
	{
		strokes: items(
			part(
				{
					...each(['path', 'color'], string),
					...numbers('width', 'opacity', 'startTimestamp', 'durationMs'),
					...each(['pressures', 'tiltAngles', 'tiltMagnitudes'], samples),
				},
				['path', 'color', 'width', 'opacity'],
			),
		),
		...numbers('width', 'height'),
	},
	['strokes', 'width', 'height'],
);

/** How a picture is drawn, on its own or in a group. */
const PICTURE = {
	transform: part(numbers('rotation')),
	pictureFill: part({
		crop,
		effects: pictureEffects,
		layer,
		unsupportedPicture: items(string),
		layout: part({
			tile: part({
				...numbers('scaleX', 'scaleY', 'offsetXEmu', 'offsetYEmu'),
				...each(['alignment', 'flip'], string),
			}),
			fillRect: insets,
			dpi: number,
		}),
	}),
	outline: line,
	geometry: part({ preset: string, adjustments }, ['preset']),
	effects,
	frameFill: fill,
	picture3d: part({
		scene: part({
			...numbers(...SCENE_NUMBERS),
			...each(['cameraPreset', 'lightRigType', 'lightRigDirection'], string),
		}),
		shape: part({
			...numbers(...SHAPE_NUMBERS),
			...each(['presetMaterial', 'bevelTopType', 'bevelBottomType'], string),
		}),
	}),
	inlineEffectExtentPx: all(number, 'left', 'top', 'right', 'bottom'),
	linkedPicture: part({ url: string, crop }, ['url']),
	ink,
	legacyInk: ink,
} satisfies { readonly [Name in keyof InlineImage]?: Reader };
const picture = part({ ...each(['partName', 'altText'], string), ...PICTURE });
/** What a chart is named by; painting it takes anything else (`docxChartPaint`). */
const chart = part({ title: string, layoutId: string });

const warp = part(
	{
		preset: string,
		guides: items(all(string, 'name', 'formula')),
	},
	['preset'],
);
const wordArt = part({
	...each(['fill', 'outline', 'shadow'], string),
	fillColor: color,
	gradient: part({ stops }),
	glow: part(numbers('radiusEmu', 'opacity')),
	reflection: part(numbers('blurRadiusEmu', 'distanceEmu', 'startOpacity', 'endOpacity', 'scaleY')),
	warp,
});

const isShallow = (value: unknown, left = MAX_DEPTH): boolean =>
	typeof value !== 'object' ||
	value === null ||
	(left > 0 && Object.values(value).every((item) => isShallow(item, left - 1)));

const FRAME = ['xPx', 'yPx', 'widthPx', 'heightPx'];

/** The fields of a drawing that are read here. */
export type DrawingField = keyof typeof PICTURE | 'shape' | 'textBoxContent';

/** The readers of a drawing's fields; `block` reads a block of its text. */
export function drawingFields(block: Reader): Readonly<Record<DrawingField, Reader>> {
	const textBoxContent = part(
		{
			blocks: items(block),
			...numbers('insetLeftEmu', 'insetTopEmu', 'insetRightEmu', 'insetBottomEmu'),
			textWarp: warp,
			wordArt,
			link: all(number, 'id', 'seq'),
		},
		['blocks'],
	);
	const fields = part(
		{
			...numbers(...FRAME),
			altText: string,
			shape: (value) => shape(value),
			textBoxContent,
			chart,
			picture,
		},
		FRAME,
	);
	const member: Reader = (value) => {
		const read = fields(value) as Partial<GroupShapeChild> | undefined;
		if (!read?.shape && !read?.chart && !read?.picture) return undefined;
		// The text of a member is laid out in its shape.
		return read.shape || !read.textBoxContent ? read : { ...read, textBoxContent: undefined };
	};
	const shape = part(
		{
			preset: string,
			customGeometryXml: markup,
			vmlPaths: items(part({ commands, ...numbers('width', 'height') }, ['commands'])),
			textPath: part({ lines: textPathLines, fontFamily: string }, ['lines']),
			groupChildren: items(member),
			groupExtent: all(number, ...FRAME),
			adjustments,
			fill,
			line,
			...each(['fillRef', 'lineRef', 'effectRef'], part({ color })),
			effects,
			fontColor: color,
			text: items(string),
			textColor: string,
			...numbers('groupTextSizePt', 'rotation'),
		},
		['preset'],
	);
	const bounded = Object.entries({ ...PICTURE, shape, textBoxContent }).map(
		([name, read]): [string, Reader] => [
			name,
			(value) => (isShallow(value) ? read(value) : undefined),
		],
	);
	return Object.fromEntries(bounded) as Record<DrawingField, Reader>;
}
