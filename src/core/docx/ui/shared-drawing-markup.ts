// What is left of a drawing or a theme of a shared document when some of its markup is left out
// (`shared-markup.ts`). A writer that builds something from its fields alone refuses some that only
// their markup describes, and a save must not fail for that: here they become something it can write.
import type { GroupShapeChild, ShapeSpec } from '../shape-model';
import type { InlineImage, TextRun } from '../model';
import { decodeImageDataUrl } from '../../opc/package-image';

export type Fields = Record<string, unknown>;

export function omit<T extends object, K extends keyof T>(value: T, ...names: K[]): Omit<T, K> {
	const kept = { ...value };
	for (const name of names) delete kept[name];
	return kept;
}

/** More groups in one another than any drawing has. */
const MAX_GROUPS = 100;

/** Whether a new group can be written: one that holds a picture is only kept as it was read. */
const writableGroup = ({ groupChildren }: ShapeSpec, depth = 0): boolean =>
	Array.isArray(groupChildren) &&
	depth < MAX_GROUPS &&
	groupChildren.every((child?: Partial<GroupShapeChild>) =>
		child?.shape
			? !child.shape.groupChildren || writableGroup(child.shape, depth + 1)
			: child?.chart,
	);

/** Whether saving can write `image` as a new drawing, from its fields alone. */
const writable = ({ shape, chart, ink, payload, pictureWatermark, ...image }: InlineImage) =>
	!!(
		(image.partName && !image.unsupported) ||
		(shape?.groupChildren ? writableGroup(shape) : shape?.editable) ||
		chart?.chartSpace ||
		chart?.chartExSpace ||
		ink ||
		payload ||
		pictureWatermark
	);

/** A run with the text of its drawing in place of the drawing. */
export function runWithDrawingText({ image, ...run }: TextRun): TextRun {
	const { altText, textBoxText }: Partial<Record<string, unknown>> = { ...image };
	const text = Array.isArray(textBoxText)
		? textBoxText.filter((line) => typeof line === 'string').join(' ')
		: '';
	return { ...run, text: typeof altText === 'string' ? altText : text };
}

/** A run whose drawing is written from its fields, or as its text where that cannot be done. */
export function runWithoutDrawingMarkup(run: TextRun): TextRun {
	const image: InlineImage = omit(run.image!, 'sourceXml', 'sourceRelationships');
	if (!writable(image)) return runWithDrawingText(run);
	// The parts of a chart are in the file it was copied from: it is written with parts of its own.
	if (image.chart) image.chart = omit(image.chart, 'relId', 'partName', 'workbookPartName');
	return { ...run, image };
}

/** The markup of a diagram's parts, which a new diagram is nothing without. */
export const isDiagramPart = (name: string) => /^(?:data|layout|colors|quickStyle)Xml$/.test(name);

/**
 * How a drawing refers to something in the package: `embed` and `link` to pictures, or a `chart`.
 * A `line` is an outline drawn with a picture: it names that only by its markup.
 */
export type Reference = 'embed' | 'link' | 'chart' | 'line';

/**
 * Whether a field holds a DrawingML fill. The fill of the page is read for painting only and names a
 * part where the others name a relationship; `textFill` and `shadingFill` are colours, of no `kind`.
 */
const isFill = (name: string) => /fill$/i.test(name) && name !== 'pageFill';
const isLine = (name: string) => /(?:line|^lineStyles)$/i.test(name);
const NONE = { kind: 'none' };
const relIdOf = (value: unknown) => (value as { relId?: unknown } | undefined)?.relId;

/** The relationships that the object `value`, found under `name`, refers to by their ids. */
export function referencesOf(name: string, value: Fields): [Reference, unknown][] {
	if (isFill(name) && value.kind === 'picture')
		return [
			['embed', value.relId],
			['link', value.linkRelId],
		];
	if (isLine(name) && (value.fill as Fields | undefined)?.kind === 'picture')
		return [['line', JSON.stringify([value.fill, value.sourceXml])]];
	if (name === 'image' || name === 'picture') return value.partName ? [['embed', value.relId]] : [];
	return name === 'groupChildren' && value.chart ? [['chart', relIdOf(value.chart)]] : [];
}

/** The ids that a Format pane gives new pictures of a chart until it is saved. */
const PENDING = /^chartPicturePending\d+$/;
const pictureOf = (from: unknown, id: string): unknown =>
	typeof from === 'object' && from !== null && Object.hasOwn(from, id)
		? (from as Fields)[id]
		: undefined;

/** Whether the object found under `name` can bring pictures of its own (`bringsPicture`). */
export const hasPictures = (name: string, value: object): boolean =>
	name === 'chartSpace'
		? 'pictureSources' in value
		: (name === 'layoutSource' || name === 'drawing') && 'pictureParts' in value;

/** Some data URLs that hold a picture: each edit of a chart asks for the same ones again. */
const decoded = new Set<string>();
function isPicture(url: string): boolean {
	if (decoded.has(url)) return true;
	if (!decodeImageDataUrl(url)) return false;
	if (decoded.size > 31) decoded.clear();
	return !!decoded.add(url);
}

/**
 * Whether one of the objects around a fill brings the picture it names by `id`: a chart the new
 * ones that saving stores, a diagram the parts that saving relates.
 */
export const bringsPicture = (around: readonly Fields[], id: string): boolean =>
	around.some(({ pictureSources, pictureParts }) => {
		const url = PENDING.test(id) && pictureOf(pictureSources, id);
		if (typeof url === 'string' && isPicture(url)) return true;
		const part = pictureOf(pictureParts, id);
		return typeof part === 'string' && /^[\w.-]+$/.test(id) && /^word\/media\/[\w.-]+$/.test(part);
	});

/** A picture fill without the relationships that `known` does not know, or no fill. */
function knownPicture(
	name: string,
	fill: Fields,
	known: (reference: Reference, id: unknown) => boolean,
) {
	let kept = fill;
	if (kept.relId !== undefined && !known('embed', kept.relId)) kept = omit(kept, 'relId');
	if (kept.linkRelId !== undefined && !known('link', kept.linkRelId))
		kept = omit(kept, 'linkRelId');
	// The picture of a run is written from its part, and its fill only for the crop and the effects.
	return name === 'pictureFill' || kept.sourceXml || kept.relId || kept.linkRelId ? kept : NONE;
}

/** The element that the markup of a fill has to be, by the kind of the fill. */
const ROOTS: ReadonlyMap<unknown, string> = new Map([
	['picture', 'blipFill'],
	['pattern', 'pattFill'],
	['gradient', 'gradFill'],
]);

/** Whether `value`, found under `name`, has the markup of something else, which its writer refuses. */
function hasOtherMarkup(name: string, { kind, sourceXml }: Fields): boolean {
	const root = isFill(name) ? ROOTS.get(kind) : isLine(name) ? 'ln' : undefined;
	if (!root || !sourceXml) return false;
	return (
		typeof sourceXml !== 'string' || /^\s*<(?:[\w.-]+:)?([\w.-]+)/.exec(sourceXml)?.[1] !== root
	);
}

/** Whether the writer of `value`, found under `name`, refuses its fill, which only markup describes. */
function unwritableFill(
	name: string,
	value: Fields,
	known: (reference: Reference, id: unknown) => boolean,
): boolean {
	const { kind, fill, sourceXml } = value;
	const of = (fill as Fields | undefined)?.kind;
	if (of === 'picture' && isLine(name))
		return !sourceXml || !referencesOf(name, value).every(([, id]) => known('line', id));
	return (
		!sourceXml && of === 'unsupported' && (kind === 'fillOverlay' || /fillStyles$/i.test(name))
	);
}

/**
 * `value`, found under `name` or in the list of that name, as it can be saved; undefined when it
 * has to go. `changed` says that markup in it was left out.
 */
export function savablePart(
	name: string,
	value: Fields,
	changed: boolean,
	known: (reference: Reference, id: unknown) => boolean,
): Fields | undefined {
	const { kind } = value;
	if (hasOtherMarkup(name, value)) return savablePart(name, omit(value, 'sourceXml'), true, known);
	if (isFill(name) && kind === 'picture') return knownPicture(name, value, known);
	if (name === 'groupChildren' && value.chart) {
		const id = relIdOf(value.chart);
		return id && !known('chart', id) ? undefined : value;
	}
	// Saving keeps the pictures of a diagram as markup.
	if (name === 'pictures' && value.fill && !(value.fill as Fields).sourceXml) return undefined;
	if (unwritableFill(name, value, known)) return { ...value, fill: NONE };
	if (!changed) return value;
	if (isFill(name)) return kind === 'pattern' && !value.preset ? NONE : value;
	// The writer copies the markup of these, or refuses to make them anew.
	if (name === 'effects' && (kind === 'unsupported' || kind === 'artistic')) return undefined;
	if (name === 'picture3d' || (name === 'bullet' && kind === 'picture')) return undefined;
	return name === 'items' && kind === 'unknown' ? undefined : value;
}
