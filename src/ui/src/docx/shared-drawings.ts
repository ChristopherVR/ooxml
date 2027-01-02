// The drawings of a document model, told apart by a digest: a chart with its picture can be some
// megabytes, and a shared document sees many versions of it.
import type { DocumentModel, PendingMediaPart, TextRun } from 'ooxml-core/docx';
import { isKeptDrawing, runWithDrawingText } from 'ooxml-core/docx/ui';

type Image = NonNullable<TextRun['image']>;

const digests = new WeakMap<object, string>();

/**
 * More lists and objects in one another than a drawing or a table has, and few enough for the stack:
 * each takes some calls, and the caller has used a part of it.
 */
const MAX_DEPTH = 250;

/** The JSON of `value`; empty for one that is nested deeper than can be written. */
function jsonOf(value: unknown): string {
	try {
		return JSON.stringify(value) ?? '';
	} catch {
		return '';
	}
}

/**
 * A key of the JSON of `value`: its length and 64 bits of hash. It is not cryptographic: somebody who
 * makes a drawing with the key of one of the user's own only has theirs count as the user's, so that
 * a save it breaks fails instead of leaving it out.
 */
export function digestOf(value: unknown): string {
	const known = typeof value === 'object' && value ? digests.get(value) : undefined;
	if (known) return known;
	const text = jsonOf(value);
	let [one, two] = [0xdeadbeef, 0x41c6ce57];
	for (let index = 0; index < text.length; index++) {
		const code = text.charCodeAt(index);
		one = Math.imul(one ^ code, 0x9e3779b1);
		two = Math.imul(two ^ code, 0x5f356495);
		one ^= one >>> 15;
		two ^= two >>> 13;
	}
	const digest = [text.length, one >>> 0, two >>> 0].map((part) => part.toString(36)).join('.');
	if (typeof value === 'object' && value) digests.set(value, digest);
	return digest;
}

/** Whether two plain values are equal; long texts are compared without making a copy of them. */
function same(one: unknown, other: unknown, depth = 0): boolean {
	if (one === other) return true;
	if (typeof one !== 'object' || typeof other !== 'object' || !one || !other) return false;
	if (depth > MAX_DEPTH) return false;
	const [keys, others] = [Object.keys(one), Object.keys(other)];
	return (
		keys.length === others.length &&
		Array.isArray(one) === Array.isArray(other) &&
		keys.every((key) => same((one as Fields)[key], (other as Fields)[key], depth + 1))
	);
}
type Fields = Record<string, unknown>;

/** `value` with each run that holds a drawing as `map` gives it; the same object when none changes. */
function mapDrawings(
	value: unknown,
	map: (run: TextRun) => TextRun,
	inRuns = false,
	depth = 0,
): unknown {
	if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value)) return value;
	if (depth > 2 * MAX_DEPTH) return value;
	if (Array.isArray(value)) {
		const items = value.map((item) => mapDrawings(item, map, inRuns, depth + 1));
		return items.some((item, index) => item !== value[index]) ? items : value;
	}
	if (inRuns && 'image' in value && value.image) {
		const run = map(value as TextRun);
		if (run !== value) return run;
	}
	let result = value as Fields;
	for (const [key, item] of Object.entries(value)) {
		const mapped = mapDrawings(item, map, key === 'runs', depth + 1);
		if (mapped === item) continue;
		if (result === value) result = { ...result };
		result[key] = mapped;
	}
	return result;
}

/** `model` with the text of `drawings` in their place. */
export const withoutDrawings = (
	model: DocumentModel,
	drawings: ReadonlySet<string>,
): DocumentModel =>
	drawings.size
		? (mapDrawings(model, (run) =>
				drawings.has(digestOf(run.image)) ? runWithDrawingText(run) : run,
			) as DocumentModel)
		: model;

/** The runs of `part` with a drawing. */
export function drawingRuns(part: unknown): TextRun[] {
	const found: TextRun[] = [];
	mapDrawings(part, (run) => {
		found.push(run);
		return run;
	});
	return found;
}
export const drawingsOf = (part: unknown): Set<string> =>
	new Set(drawingRuns(part).map(({ image }) => digestOf(image)));

/** The id of a drawing that was pasted with the parts it needs (`CarriedDrawing.copy`). */
const PASTED = /^c\d+-\d+-\d+x$/u;
/** More names, or longer ones, are no help in a message; they can come from others. */
const MAX_NAMES = 10;
const MAX_NAME = 60;

/**
 * The drawings of `model` that were pasted in another person's editor, which alone has the parts they
 * need: a room holds pictures only. Nothing of them is written. Their names, by their id.
 */
export function pastedElsewhere(
	model: DocumentModel,
	pending: ReadonlyMap<string, PendingMediaPart>,
): Map<string, string> {
	const found = new Map<string, string>();
	for (const { image } of drawingRuns(model)) {
		const { drawingId: id = '', drawingName, altText, unsupported } = image!;
		if (!PASTED.test(id) || pending.get(id)?.drawing || !isKeptDrawing(image!)) continue;
		found.set(id, (drawingName || altText || unsupported || '?').slice(0, MAX_NAME));
	}
	return found;
}
/** The names as a message has them. */
export const listed = (names: Iterable<string>): string => {
	const all = [...names];
	return all.slice(0, MAX_NAMES).join(', ') + (all.length > MAX_NAMES ? ', ...' : '');
};

/** The fields of `model`, and the items of its lists, that `other` does not share. */
function partsNotIn(model: DocumentModel, other: DocumentModel): unknown[] {
	const theirs = other as unknown as Fields;
	return Object.entries(model).flatMap(([key, value]) => {
		const shared = theirs[key];
		if (value === shared) return [];
		if (!Array.isArray(value) || !Array.isArray(shared)) return [value];
		const items = new Set<unknown>(shared);
		return value.filter((item) => !items.has(item));
	});
}

/**
 * The drawings that a change took away and brought. Those that only stand in a part that changed
 * (somebody types beside a chart) are found by comparing them, which is much cheaper than a digest.
 */
export function changedDrawings(
	before: DocumentModel,
	after: DocumentModel,
): { gone: string[]; come: string[] } {
	const images = (one: DocumentModel, other: DocumentModel) =>
		drawingRuns(partsNotIn(one, other)).map(({ image }) => image as Image);
	const [old, now] = [images(before, after), images(after, before)];
	while (old.length && now.length && same(old[0], now[0])) {
		old.shift();
		now.shift();
	}
	while (old.length && now.length && same(old.at(-1), now.at(-1))) {
		old.pop();
		now.pop();
	}
	return { gone: old.map(digestOf), come: now.map(digestOf) };
}

/** What the check of a shared document left out of it. */
export interface LeftOut {
	/** The drawings of which only the text is left. */
	drawings: Set<string>;
	/** Any other markup. */
	other: Set<string>;
}

/**
 * What `checked`, made from `raw` by the check, does not have. Only what it changed is read, and
 * nothing of the drawings with an id in `except`.
 */
export function leftOutOf(
	raw: unknown,
	checked: unknown,
	except: ReadonlyMap<string, unknown> = new Map(),
): LeftOut {
	const found: LeftOut = { drawings: new Set(), other: new Set() };
	const compare = (key: string, one: unknown, other: unknown): void => {
		if (one === other || one === undefined || one === '') return;
		const lists = Array.isArray(one) && Array.isArray(other);
		if (typeof one !== 'object' || typeof other !== 'object' || !one || !other)
			found.other.add(`${key} ${digestOf(one)}`);
		else if (lists && one.length !== other.length) {
			const kept = new Set<unknown>(other);
			for (const item of one) if (!kept.has(item)) found.other.add(`${key} ${digestOf(item)}`);
		} else if (lists) one.forEach((item, index) => compare(key, item, other[index]));
		else if (except.has((one as TextRun).image?.drawingId ?? '')) {
			const [{ image: _one, ...run }, { image: _other, ...left }] = [one, other] as [
				TextRun,
				TextRun,
			];
			compare(key, run, left);
		} else if ((one as TextRun).image && !(other as TextRun).image)
			found.drawings.add(digestOf((one as TextRun).image));
		else
			for (const [name, item] of Object.entries(one)) compare(name, item, (other as Fields)[name]);
	};
	compare('', raw, checked);
	return found;
}
