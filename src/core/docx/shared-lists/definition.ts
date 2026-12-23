// List definitions as one editor of a shared document sends them to the others. Every editor keeps
// its own numbering catalog, so a definition travels whole: its resolved levels, under the `numId`
// its paragraphs name. What arrives was written by someone else: it is rebuilt from known fields,
// each within bounds, and one that is no list is left out.
import { each, integer, list, object, on, oneOf, when, within, type Reader } from '../data-readers';
import { isStNumberFormat } from '../generated/wml-simple-types';
import type { DocumentModel } from '../model';
import { listLevels, nextId } from '../numbering-editing';
import type {
	AbstractNumDefinition,
	NumberingCatalog,
	NumberingLevelDefinition,
	NumDefinition,
} from '../numbering-model';
import { MAX_LIST_START, MIN_LIST_START, resolveNumberingLevel } from '../numbering-parse';
import { isNumberForm, isNumberSpacing } from '../number-typography';

/** The largest text of one definition, in characters. */
export const MAX_SHARED_LIST_TEXT = 32 * 1024;
const MAX_NUM_ID = 2 ** 31 - 1;
/** 22 inches, the widest page Word has. */
const MAX_TWIPS = 31_680;

/** What a document knows of its lists: a model, or what a file had when it was read. */
export interface ListSource {
	readonly numberingCatalog?: NumberingCatalog | undefined;
	readonly paragraphStyles?: DocumentModel['paragraphStyles'] | undefined;
}

export interface SharedListDefinition {
	levels: NumberingLevelDefinition[];
}

/** Characters XML has no form for would make every later save fail. */
const plain =
	(max: number): Reader =>
	(value) =>
		typeof value === 'string' &&
		value.length <= max &&
		// oxlint-disable-next-line no-control-regex
		!/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/.test(value)
			? value
			: undefined;
const whole =
	(low: number, high: number): Reader =>
	(value) =>
		integer(value) === undefined ? undefined : within(low, high)(value);
const twips = whole(0, MAX_TWIPS);

const markerFormat = object({
	fontFamily: plain(255),
	fontSizeHalfPoints: whole(2, 3276),
	color: when((value) => typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value)),
	...each(['bold', 'italic', 'underline', 'strike', 'doubleStrike', 'caps'], (value) =>
		typeof value === 'boolean' ? value : undefined,
	),
	numSpacing: when(isNumberSpacing),
	numForm: when(isNumberForm),
});

const readDefinition = object(
	{
		levels: list(
			9,
			object(
				{
					level: whole(0, 8),
					start: whole(MIN_LIST_START, MAX_LIST_START),
					startWasOmitted: on,
					numFmt: when(isStNumberFormat),
					numFmtFormat: plain(255),
					lvlText: plain(255),
					paragraphStyleId: when((value) => value !== '' && plain(255)(value) !== undefined),
					lvlJc: oneOf('left', 'center', 'right'),
					indentLeftTwips: whole(-MAX_TWIPS, MAX_TWIPS),
					hangingTwips: twips,
					firstLineTwips: twips,
					isLgl: on,
					lvlRestart: whole(0, 9),
					suffix: oneOf('tab', 'space', 'none'),
					tabStopTwips: twips,
					legacy: object({ enabled: on, indentTwips: twips, spaceTwips: twips }),
					markerFormat,
				},
				['level', 'start', 'numFmt', 'lvlText'],
			),
		),
	},
	['levels'],
);

/** Whether `id` can name a list: a positive whole number, written without anything else. */
export const isSharedListId = (id: string): boolean =>
	/^[1-9]\d{0,9}$/.test(id) && Number(id) <= MAX_NUM_ID;

/** The levels of the list `numId` as they apply. */
export function levelsOf(catalog: NumberingCatalog, numId: string): NumberingLevelDefinition[] {
	const levels: NumberingLevelDefinition[] = [];
	for (let level = 0; level < 9; level++) {
		const found = resolveNumberingLevel(catalog, numId, level);
		if (found) levels.push({ ...found, level });
	}
	return levels;
}

/**
 * The text that gives others the list `numId`, or undefined when there is no such list or it is too
 * large. A level with a picture bullet goes with the character it has beside the picture.
 */
export function sharedListText(
	catalog: NumberingCatalog | undefined,
	numId: string,
): string | undefined {
	if (!catalog || !isSharedListId(numId)) return undefined;
	const levels = levelsOf(catalog, numId).map(({ pictureBulletId: _picture, ...level }) => level);
	if (!levels.length) return undefined;
	const text = JSON.stringify({ levels } satisfies SharedListDefinition);
	return text.length <= MAX_SHARED_LIST_TEXT ? text : undefined;
}

/** The definition in `text`, checked; undefined when it is none. */
export function readSharedList(text: unknown): SharedListDefinition | undefined {
	if (typeof text !== 'string' || text.length > MAX_SHARED_LIST_TEXT) return undefined;
	try {
		const read = readDefinition(JSON.parse(text)) as SharedListDefinition | undefined;
		// Throws for what the levels cannot be together, such as two with one number.
		return read && Object.keys(listLevels(read.levels)).length ? read : undefined;
	} catch {
		return undefined;
	}
}

/** A list with the number it goes under. */
export type NumberedList = readonly [numId: string, levels: readonly NumberingLevelDefinition[]];

/**
 * `catalog` with each of `lists`, whose levels were checked (`listLevels`), under its own number, all
 * in one copy. A list that had the number goes, with its definition unless another list uses that.
 */
export function withListDefinitions(
	catalog: NumberingCatalog | undefined,
	lists: readonly NumberedList[],
): NumberingCatalog {
	const abstractNums: Record<string, AbstractNumDefinition> = { ...(catalog?.abstractNums ?? {}) };
	const nums: Record<string, NumDefinition> = { ...(catalog?.nums ?? {}) };
	let next = Number(nextId(Object.keys(abstractNums), 0));
	const replaced = new Set<string>();
	for (const [numId, levels] of lists) {
		if (Object.hasOwn(nums, numId)) replaced.add(nums[numId]!.abstractNumId);
		const id = String(next++);
		const copied = Object.fromEntries(levels.map((level) => [level.level, { ...level }]));
		abstractNums[id] = { id, levels: copied };
		nums[numId] = { id: numId, abstractNumId: id };
	}
	if (replaced.size) {
		for (const { abstractNumId } of Object.values(nums)) replaced.delete(abstractNumId);
		for (const id of replaced) delete abstractNums[id];
	}
	return { ...catalog, abstractNums, nums, warnings: catalog?.warnings ?? [] };
}

/**
 * `model` with the lists of `file` only, as someone who joins a room starts: the text comes from the
 * room, and a list made here before could have the number of another one there. Styles are numbered
 * as in the file.
 */
export function withFileLists(model: DocumentModel, file: ListSource | undefined): DocumentModel {
	const { numberingCatalog: _own, paragraphStyles, ...rest } = model;
	const catalog = file?.numberingCatalog;
	const styles = Object.entries(paragraphStyles?.styles ?? {}).map(([id, style]) => {
		const { numbering, ...others } = style;
		if (!numbering || Object.hasOwn(catalog?.nums ?? {}, String(numbering.numId)))
			return [id, style] as const;
		const before = file?.paragraphStyles?.styles[id]?.numbering;
		return [id, before ? { ...others, numbering: before } : others] as const;
	});
	return {
		...rest,
		...(catalog && { numberingCatalog: catalog }),
		...(paragraphStyles && {
			paragraphStyles: { ...paragraphStyles, styles: Object.fromEntries(styles) },
		}),
	};
}

/** `catalog` for a document that others define lists in too (`NumberingCatalog.shared`). */
export const sharedNumbering = (catalog: NumberingCatalog | undefined): NumberingCatalog =>
	catalog?.shared
		? catalog
		: { ...(catalog ?? { abstractNums: {}, nums: {}, warnings: [] }), shared: true };
