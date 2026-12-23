// What a drawing's shape and text box hold, as an attribute that a co-author's editor can write
// anything into has it. The code that draws them takes them as the parser reads them, so whatever is
// something else is left out here: a colour without a value, a number that is none, text that is
// stretched line by line, a group in a group without end. All that the parser reads passes, and is
// the same object afterwards.
import { each, isObject, oneOf, text, when, type Reader } from '../data-readers';
import { MAX_TEXT_PATH_CHARS, MAX_TEXT_PATH_LINES, type GroupShapeChild } from '../shape-model';
import { parseXml } from '../xml';

/** Lists and objects in one another: more than a file's groups make, and few enough for the stack. */
const MAX_DEPTH = 250;
/** The adjustments of a shape: far more than any preset has. */
const MAX_ADJUSTMENTS = 1000;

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

const color = part(
	{
		value: string,
		transforms: items(all(string, 'name', 'value')),
		fallback: string,
	},
	['value', 'transforms'],
);
const stops = items(part({ position: number, color }, ['position', 'color']));
const FILL = { color, stops, angle: number, fillToRect: all(number, 'l', 't', 'r', 'b') };
/** A fill, which is nothing without its colour or its stops. */
const fill: Reader = (value) => {
	const kind = (value as { kind?: unknown } | null | undefined)?.kind;
	return part(FILL, [kind === 'solid' ? 'color' : kind === 'gradient' ? 'stops' : 'kind'])(value);
};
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
const adjustments = when(
	(value) => isObject(value) && Object.keys(value).length <= MAX_ADJUSTMENTS,
);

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

const picture = part({
	...each(['partName', 'altText'], string),
	transform: part(numbers('rotation')),
	pictureFill: part({
		crop: part(numbers('cropLeft', 'cropTop', 'cropRight', 'cropBottom')),
	}),
	outline: line,
	geometry: part({ preset: string, adjustments }, ['preset']),
});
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

/** The readers of a drawing's `shape` and `textBoxContent`; `block` reads a block of its text. */
export function drawingFields(block: Reader): Readonly<Record<'shape' | 'textBoxContent', Reader>> {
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
			effects: part({ effects: items(effect) }, ['effects']),
			fontColor: color,
			text: items(string),
			textColor: string,
			...numbers('groupTextSizePt', 'rotation'),
		},
		['preset'],
	);
	const bounded =
		(read: Reader): Reader =>
		(value) =>
			isShallow(value) ? read(value) : undefined;
	return { shape: bounded(shape), textBoxContent: bounded(textBoxContent) };
}
