// What a three-way merge of saved files says about changes it will not decide: where each one is,
// what every version has there and, once someone has chosen, which version to take. Shared by the
// mergers of every format; none of it reads or writes a document.
import { sha256 } from '../digest/sha256';

/** The version to take at an overlap: the one on this device, or the stored one. */
export type MergeSide = 'mine' | 'theirs';
/** The chosen version of each overlap, by its id. */
export type MergeChoices = Readonly<Record<string, MergeSide>>;

/** One step towards the place of an overlap, from the outside in: slide 3, then a shape's name. */
export interface MergeOverlapStep {
	kind:
		| 'paragraph'
		| 'section'
		| 'style'
		| 'table'
		| 'row'
		| 'column'
		| 'header'
		| 'footer'
		| 'footnote'
		| 'endnote'
		| 'comment'
		| 'slide'
		| 'notes'
		| 'layout'
		| 'master'
		| 'page'
		| 'shape'
		| 'sheet'
		| 'cell'
		| 'note'
		| 'text'
		| 'position'
		| 'format'
		| 'cells'
		| 'rows'
		| 'columns'
		| 'filter'
		| 'validation'
		| 'conditionalFormatting'
		| 'definedName'
		| 'thread'
		| 'connection'
		| 'data'
		| 'chart'
		| 'smartArt'
		| 'picture'
		| 'object'
		| 'macros'
		| 'ribbon'
		| 'settings'
		| 'document';
	number?: number;
	/** The last one of a run of paragraphs, slides or rows that starts at `number`. */
	to?: number;
	name?: string;
}

/** What one version has at an overlap, as bounded plain text. */
export interface MergePreview {
	/** U+FFFC stands for a picture or another object. */
	text: string;
	/** Formatting and other properties in which the versions differ, such as `rPr/color: FF0000`. */
	details?: readonly string[];
	/** Something of this version is left out of `text` or `details`. */
	truncated?: boolean;
}

/** Changes of both versions that need a decision. The chosen version is taken there as a whole. */
export interface MergeOverlap {
	/** The same as long as the place and what the three versions have there stay the same. */
	id: string;
	/** The package part or, for Excel and Visio, the entry it is in. */
	part: string;
	/** Both changed it, one removed what the other changed, or both added something there. */
	kind: 'edited' | 'removed' | 'added';
	/** The place in English, such as `Slide 3, Title 1`. */
	where: string;
	place: readonly MergeOverlapStep[];
	/** `null` where a version has nothing. */
	base: MergePreview | null;
	mine: MergePreview | null;
	theirs: MergePreview | null;
}

/** More overlaps than this are too many to choose one by one, and to look for. */
export const MAX_OVERLAPS = 500;

const MAX_TEXT = 300;
const LEAD = 40;
const MAX_DETAILS = 12;
const MAX_DETAIL = 120;
const MAX_NAME = 80;

const NAMES: Partial<Record<MergeOverlapStep['kind'], string>> = {
	position: 'position and size',
	format: 'formatting',
	notes: 'Notes of slide',
	row: 'row',
	column: 'column',
	conditionalFormatting: 'conditional formatting',
	definedName: 'name',
	thread: 'comment thread',
	smartArt: 'SmartArt',
	document: 'whole document',
};

/** The place of an overlap in English. */
export function describePlace(place: readonly MergeOverlapStep[]): string {
	const text = place
		.map(({ kind, number, to, name }) => {
			if ((kind === 'cell' || kind === 'cells') && name) return name;
			if (name && (kind === 'shape' || kind === 'sheet')) return name;
			const label = NAMES[kind] ?? kind;
			const isRun = number !== undefined && to !== undefined && to > number;
			const count = isRun ? `${number} to ${to}` : number;
			return [label, count, name].filter((part) => part !== undefined).join(' ');
		})
		.join(', ');
	return text.charAt(0).toUpperCase() + text.slice(1);
}

const isHalf = (text: string, at: number) => /[\uDC00-\uDFFF]/u.test(text.charAt(at));
const clean = (text: string) =>
	// oxlint-disable-next-line no-control-regex -- a preview shows no control characters.
	text.replace(/\r\n?/gu, '\n').replace(/[\u0000-\u0008\u000B-\u001F\u007F]/gu, '');

/** The same stretch of each text, from shortly before the first difference. */
function excerpts(texts: readonly (string | undefined)[]): { text: string; cut: boolean }[] {
	const present = texts.filter((text) => text !== undefined);
	let same = 0;
	if (present.some((text) => text.length > MAX_TEXT))
		while (
			present.every((text) => same < text.length && text.charAt(same) === present[0]!.charAt(same))
		)
			same++;
	let from = same > LEAD ? same - LEAD : 0;
	if (from && isHalf(present[0]!, from)) from--;
	return texts.map((text = '') => {
		let to = Math.min(text.length, from + MAX_TEXT);
		if (to < text.length && isHalf(text, to)) to--;
		return {
			text: `${from ? '\u2026' : ''}${text.slice(from, to)}${to < text.length ? '\u2026' : ''}`,
			cut: from > 0 || to < text.length,
		};
	});
}

/** The entries of each list that the other versions do not have as often. */
function differing(lists: readonly (readonly string[] | undefined)[]): string[][] {
	const counts = lists.map((list) => {
		const own = new Map<string, number>();
		for (const entry of list ?? []) own.set(entry, (own.get(entry) ?? 0) + 1);
		return own;
	});
	const present = counts.filter((_, at) => lists[at]);
	return lists.map((list, at) =>
		list
			? [...counts[at]!.keys()].filter(
					(entry) =>
						new Set(present.map((own) => own.get(entry) ?? 0)).size > 1 || present.length < 2,
				)
			: [],
	);
}

/** What a version has at an overlap, before it is cut to a preview. */
export interface OverlapContent {
	text: string;
	properties: readonly string[];
}

/** Previews of what the base and both versions have; undefined for one that has nothing. */
export function previewVersions(
	versions: readonly (OverlapContent | undefined)[],
): (MergePreview | null)[] {
	const texts = excerpts(versions.map((version) => version && clean(version.text)));
	const properties = differing(versions.map((version) => version?.properties));
	return versions.map((version, at) => {
		if (!version) return null;
		const all = properties[at]!;
		const details = all
			.slice(0, MAX_DETAILS)
			.map((entry) =>
				entry.length > MAX_DETAIL ? `${clean(entry.slice(0, MAX_DETAIL))}\u2026` : clean(entry),
			);
		const { text, cut } = texts[at]!;
		return {
			text,
			...(details.length ? { details } : {}),
			...(cut || all.length > MAX_DETAILS || all.some((entry) => entry.length > MAX_DETAIL)
				? { truncated: true }
				: {}),
		};
	});
}

/** An id for a place and what the three versions have there: other content gets another id. */
export function overlapId(...facts: readonly unknown[]): string {
	const digest = sha256(
		new TextEncoder().encode(JSON.stringify(facts.map((fact) => fact ?? null))),
	);
	return Array.from(digest.subarray(0, 12), (byte) => byte.toString(16).padStart(2, '0')).join('');
}

/** An overlap for the dialog; `source` is all of what the versions have, in markup for example. */
export function describeOverlap(input: {
	part: string;
	path: string;
	place: readonly MergeOverlapStep[];
	/** Base, mine and theirs. */
	content: readonly (OverlapContent | undefined)[];
	source: readonly unknown[];
}): MergeOverlap {
	const [base, mine, theirs] = previewVersions(input.content);
	const place = input.place.map((step) => ({
		...step,
		...(step.name === undefined ? {} : { name: clean(step.name).slice(0, MAX_NAME) }),
	}));
	return {
		id: overlapId(input.part, input.path, ...input.source),
		part: input.part,
		kind: !base ? 'added' : mine && theirs ? 'edited' : 'removed',
		where: describePlace(place),
		place,
		base: base!,
		mine: mine!,
		theirs: theirs!,
	};
}

/** The choice for an overlap, if it is one: what a host passes in is not trusted to be. */
export function chosenSide(choices: MergeChoices | undefined, id: string): MergeSide | undefined {
	const side = choices && Object.hasOwn(choices, id) ? choices[id] : undefined;
	return side === 'mine' || side === 'theirs' ? side : undefined;
}

interface ChoiceResult {
	status: 'merged' | 'unresolved';
	issues?: readonly string[];
	overlaps?: readonly MergeOverlap[];
}

/**
 * How large the units are that a merger offers: `fine` for the smallest it can name at each place,
 * `block` for what surrounds them (a run of paragraphs, a shape, a sheet) and `part` for a whole
 * story, slide, page or sheet with everything that belongs to it.
 */
export type OverlapLevel = 'fine' | 'block' | 'part';

/**
 * Runs a merge and offers its overlaps for a choice only where choosing leads somewhere: taking
 * one version at all of them has to pass every check of the merge, or show further overlaps. Where
 * it does not, or there are too many, the next of `levels` offers larger units. An id belongs to one
 * level, so a host passes the choices back without knowing about levels.
 */
export async function offerChoices<T extends ChoiceResult>(
	run: (choices: MergeChoices | undefined, level: OverlapLevel) => Promise<T>,
	choices: MergeChoices | undefined,
	levels: readonly OverlapLevel[] = ['fine'],
): Promise<T> {
	let first: T | undefined;
	for (const level of levels) {
		const result = await offerAt((own) => run(own, level), choices);
		if (result.status === 'merged' || result.overlaps?.length) return result;
		first ??= result;
	}
	return first!;
}

async function offerAt<T extends ChoiceResult>(
	run: (choices: MergeChoices | undefined) => Promise<T>,
	choices: MergeChoices | undefined,
): Promise<T> {
	const result = await run(choices);
	const { overlaps } = result;
	if (result.status === 'merged' || !overlaps?.length) return result;
	for (const side of overlaps.length > MAX_OVERLAPS ? [] : (['mine', 'theirs'] as const)) {
		const trial = await run(Object.fromEntries(overlaps.map(({ id }) => [id, side])));
		if (trial.status === 'merged' || trial.overlaps?.length) return result;
	}
	const { overlaps: _refused, ...rest } = result;
	return rest as T;
}
