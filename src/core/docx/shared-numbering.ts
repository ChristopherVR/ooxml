// List definitions as one editor of a shared document sends them to the others. Every editor keeps
// its own numbering catalog, so a definition travels whole: its resolved levels, under the `numId`
// its paragraphs name. What arrives was written by someone else: it is rebuilt from known fields,
// each within bounds, and one that is no list is left out.
import { each, integer, list, object, on, oneOf, when, within, type Reader } from './data-readers';
import { isStNumberFormat } from './generated/wml-simple-types';
import type { DocumentModel } from './model';
import { createListDefinition, linkStylesToList } from './numbering-editing';
import type { NumberingCatalog, NumberingLevelDefinition } from './numbering-model';
import { MAX_LIST_START, MIN_LIST_START, resolveNumberingLevel } from './numbering-parse';
import { isNumberForm, isNumberSpacing } from './number-typography';

/** The largest text of one definition, in characters. */
export const MAX_SHARED_LIST_TEXT = 32 * 1024;
const MAX_NUM_ID = 2 ** 31 - 1;
/** 22 inches, the widest page Word has. */
const MAX_TWIPS = 31_680;

export interface SharedListDefinition {
	levels: NumberingLevelDefinition[];
	/** The paragraph styles its levels name are numbered by it, as a heading list's are. */
	linked?: true;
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
		linked: on,
	},
	['levels'],
);

/** Whether `id` can name a list: a positive whole number, written without anything else. */
export const isSharedListId = (id: string): boolean =>
	/^[1-9]\d{0,9}$/.test(id) && Number(id) <= MAX_NUM_ID;

/**
 * The text that gives others the list `numId`, or undefined when there is no such list or it is too
 * large. A level with a picture bullet goes with the character it has beside the picture.
 */
export function sharedListText(
	{ numberingCatalog: catalog, paragraphStyles }: DocumentModel,
	numId: string,
): string | undefined {
	if (!catalog || !isSharedListId(numId)) return undefined;
	const levels: NumberingLevelDefinition[] = [];
	for (let level = 0; level < 9; level++) {
		const found = resolveNumberingLevel(catalog, numId, level);
		if (!found) continue;
		const { pictureBulletId: _picture, ...rest } = found;
		levels.push({ ...rest, level });
	}
	if (!levels.length) return undefined;
	const linked = levels.some(({ paragraphStyleId }) => {
		const style = paragraphStyleId && paragraphStyles?.styles[paragraphStyleId];
		return style && String(style.numbering?.numId) === numId;
	});
	const text = JSON.stringify({ levels, ...(linked && { linked }) } satisfies SharedListDefinition);
	return text.length <= MAX_SHARED_LIST_TEXT ? text : undefined;
}

/** The definition in `text`, checked; undefined when it is none. */
export function readSharedList(text: unknown): SharedListDefinition | undefined {
	if (typeof text !== 'string' || text.length > MAX_SHARED_LIST_TEXT) return undefined;
	try {
		const read = readDefinition(JSON.parse(text)) as SharedListDefinition | undefined;
		return read?.levels.length ? read : undefined;
	} catch {
		return undefined;
	}
}

/**
 * `model` with the list `text` defines as `numId`. A list the model already has under that id
 * stays, and then, as when `text` defines none, `model` itself is returned.
 */
export function withSharedList(model: DocumentModel, numId: string, text: unknown): DocumentModel {
	const { numberingCatalog: catalog } = model;
	if (!isSharedListId(numId) || (catalog && Object.hasOwn(catalog.nums, numId))) return model;
	const definition = readSharedList(text);
	if (!definition) return model;
	try {
		const created = createListDefinition(catalog, definition.levels, Number(numId));
		const styles =
			definition.linked &&
			linkStylesToList(model.paragraphStyles, definition.levels, created.numId);
		return {
			...model,
			numberingCatalog: created.catalog,
			...(styles && { paragraphStyles: styles }),
		};
	} catch {
		// Two levels with one number, say.
		return model;
	}
}

/** `catalog` for a document that others define lists in too (`NumberingCatalog.shared`). */
export const sharedNumbering = (catalog: NumberingCatalog | undefined): NumberingCatalog =>
	catalog?.shared
		? catalog
		: { ...(catalog ?? { abstractNums: {}, nums: {}, warnings: [] }), shared: true };
