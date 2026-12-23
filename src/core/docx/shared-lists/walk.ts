// Every place where a model names a list by its number: paragraphs of all stories, styles, and the
// markup kept of an earlier format. One walk finds them for whoever gives lists other numbers and for
// whoever only asks which ones a file names.
import type { DocumentModel } from '../model';
import type { NumberingCatalog } from '../numbering-model';

type Fields = Record<string, unknown>;

/** Other numbers for the lists of one document. */
export interface Numbers {
	numberOf(numId: number): number;
	/** The blocks and parts done, as one edit changes few of them. */
	readonly done: WeakMap<object, unknown>;
}

/** Whether `name` holds markup kept as it was, such as the properties before a tracked change. */
const isKept = (name: string): boolean => name.endsWith('Xml');
/** The number in a `w:numId` element of kept markup. */
const IN_MARKUP = /(numId\s[^<>]{0,200}?val=["'])(\d{1,16})(?=["'])/g;

/**
 * Whether the numbers in `value`, found under `name`, are not those of the document: imported content
 * comes with lists of its own, and the building blocks of a file name those of its glossary.
 */
const isApart = (name: string, value: object): boolean =>
	name === 'importedContent' || (name === 'glossary' && (value as Fields).loaded === true);

/**
 * `value`, found under `name`, with other list numbers. What has none stays the same object. Checked
 * content (`withOwnMarkup`) is not nested too deep for this.
 */
function renumbered(name: string, value: unknown, numbers: Numbers): unknown {
	if (typeof value === 'number') return name === 'numId' ? numbers.numberOf(value) : value;
	if (typeof value === 'string')
		return isKept(name)
			? value.replace(IN_MARKUP, (_all, head: string, id) => head + numbers.numberOf(Number(id)))
			: value;
	if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value)) return value;
	if (isApart(name, value)) return value;
	const known = numbers.done.get(value);
	if (known) return known;
	const list = Array.isArray(value);
	let result = value as Fields;
	for (const key of Object.keys(value)) {
		const before = (value as Fields)[key];
		const next = renumbered(list ? name : key, before, numbers);
		if (Object.is(next, before)) continue;
		if (result === value) result = (list ? [...value] : { ...value }) as Fields;
		result[key] = next;
	}
	if (name === 'blocks') numbers.done.set(value, result);
	return result;
}

/** `model` with other list numbers and with `catalog`, which has its lists under them. */
export function withNumbers(
	model: DocumentModel,
	numbers: Numbers,
	catalog: NumberingCatalog | undefined,
): DocumentModel {
	const changes: Fields = {};
	for (const [name, value] of Object.entries(model)) {
		const next = name === 'numberingCatalog' ? catalog : renumbered(name, value, numbers);
		if (!Object.is(next, value)) changes[name] = next;
		if (typeof value === 'object' && value !== null) numbers.done.set(value, next);
	}
	return Object.keys(changes).length ? { ...model, ...changes } : model;
}

/** The numbers of `ids` instead of those it has them for. */
export const replacing = (ids: ReadonlyMap<number, number>): Numbers => ({
	numberOf: (numId) => ids.get(numId) ?? numId,
	done: new WeakMap(),
});

/** The numbers of the lists that `source`, a model or a part of one, names outside its catalog. */
export function namedLists(source: object): Set<number> {
	const named = new Set<number>();
	const numberOf = (numId: number): number => {
		named.add(numId);
		return numId;
	};
	const { numberingCatalog: _defined, ...rest } = source as Fields;
	renumbered('', rest, { numberOf, done: new WeakMap() });
	return named;
}
