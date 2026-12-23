// The numbers of the lists people make in a document they share. In the room such a list has an id
// that nobody else draws (`newNumId`), and keeps it everywhere: in the text, notes, headers and text
// boxes, in what is kept of an earlier format, on the clipboard and in undo. A file has small
// numbers, so a model that is saved or handed out gets them here, in the order of the ids: the same
// for everybody, whoever's list came first.
import type { DocumentModel } from '../model';
import { MIN_ROOM_LIST_ID, newNumId } from '../numbering-editing';
import type { NumberingCatalog, NumDefinition } from '../numbering-model';
import type { ListSource } from './definition';

/** Whether `id` is one of a list made in a room, unless a file has it. */
export const isRoomListId = (id: string): boolean =>
	/^[1-9]\d{9,15}$/.test(id) && Number(id) >= MIN_ROOM_LIST_ID && Number.isSafeInteger(Number(id));

/** The largest number to count on from: a file can have any, and Word stays far below. */
const MAX_USUAL = 32_767;

type Fields = Record<string, unknown>;

/** Other numbers for the lists of one document. */
interface Numbers {
	numberOf(numId: number): number;
	/** The blocks and parts done, as one edit changes few of them. */
	readonly done: WeakMap<object, unknown>;
}

/** Whether `name` holds markup kept as it was, such as the properties before a tracked change. */
const isKept = (name: string): boolean => name.endsWith('Xml');
/** The number in a `w:numId` element of kept markup. */
const IN_MARKUP = /(numId\s[^<>]{0,200}?val=["'])(\d{1,16})(?=["'])/g;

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
function withNumbers(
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
const replacing = (ids: ReadonlyMap<number, number>): Numbers => ({
	numberOf: (numId) => ids.get(numId) ?? numId,
	done: new WeakMap(),
});

/** Numbers that are not `used`, beginning after them; `first` when there are none. */
function freeNumbers(used: readonly string[], first: number): () => string {
	const taken = new Set(used);
	let next = used.reduce(
		(most, id) => (Number(id) <= MAX_USUAL ? Math.max(most, Number(id)) : most),
		first - 1,
	);
	return () => {
		do next++;
		while (taken.has(String(next)));
		return String(next);
	};
}

interface Saved extends Numbers {
	readonly file: ListSource | undefined;
	readonly catalog: NumberingCatalog | undefined;
}

/** `catalog` as a file has it: small numbers for the lists of a room, and for their definitions. */
function savedNumbers(catalog: NumberingCatalog | undefined, file: ListSource | undefined): Saved {
	const inFile = file?.numberingCatalog;
	const ofRoom = (id: string) => isRoomListId(id) && !Object.hasOwn(inFile?.nums ?? {}, id);
	const numbers = new Map<string, string>();
	return {
		file,
		catalog: catalog && withSmallNumbers(catalog, inFile, ofRoom, numbers),
		// One that nobody defined is no list: 0 says so in a file, and it shows no marks here either.
		numberOf(numId) {
			const id = String(numId);
			return ofRoom(id) ? Number(numbers.get(id) ?? 0) : numId;
		},
		done: new WeakMap(),
	};
}

function withSmallNumbers(
	catalog: NumberingCatalog,
	inFile: NumberingCatalog | undefined,
	ofRoom: (id: string) => boolean,
	/** Gets the number of each list of the room. */
	numbers: Map<string, string>,
): NumberingCatalog {
	const { shared, ...rest } = catalog;
	const ids = Object.keys(catalog.nums).sort((a, b) => Number(a) - Number(b));
	if (!shared && !ids.some(ofRoom)) return catalog;
	const newNumber = freeNumbers(
		ids.filter((id) => !ofRoom(id)),
		1,
	);
	const definitions = new Map(Object.keys(inFile?.abstractNums ?? {}).map((id) => [id, id]));
	const newDefinition = freeNumbers([...definitions.keys()], 0);
	/** The definitions are numbered here as they came in, which is another order for everybody. */
	const definitionOf = (id: string): string => {
		const known = definitions.get(id) ?? newDefinition();
		definitions.set(id, known);
		return known;
	};
	const nums: Record<string, NumDefinition> = {};
	for (const id of ids) {
		const num = catalog.nums[id]!;
		const abstractNumId = definitionOf(num.abstractNumId);
		if (!ofRoom(id)) {
			nums[id] = abstractNumId === num.abstractNumId ? num : { ...num, abstractNumId };
			continue;
		}
		const next = newNumber();
		numbers.set(id, next);
		nums[next] = { ...num, id: next, abstractNumId, roomId: id };
	}
	const abstractNums: NumberingCatalog['abstractNums'] = {};
	for (const [id, definition] of Object.entries(catalog.abstractNums)) {
		const next = definitionOf(id);
		abstractNums[next] = next === id ? definition : { ...definition, id: next };
	}
	return { ...rest, nums, abstractNums };
}

/** By the catalog they are for: one stays the same object until a list is added. */
const savedBy = new WeakMap<object, Saved>();
const NO_LISTS = {};

/** `model` with the numbers a file has for its lists; `file` is what the document had when opened. */
export function withSavedNumbers(model: DocumentModel, file?: ListSource): DocumentModel {
	const { numberingCatalog: catalog } = model;
	const key = catalog ?? NO_LISTS;
	let numbers = savedBy.get(key);
	if (!numbers || numbers.file !== file) savedBy.set(key, (numbers = savedNumbers(catalog, file)));
	return withNumbers(model, numbers, numbers.catalog);
}

/**
 * `model` with ids of a room for its lists that are not in `file`, as whoever starts a room gives it
 * to the others: somebody else could have another list under the same small number.
 */
export function withRoomNumbers(model: DocumentModel, file?: ListSource): DocumentModel {
	const { numberingCatalog: catalog } = model;
	if (!catalog) return model;
	const ids = new Map<number, number>();
	const nums: Record<string, NumDefinition> = {};
	for (const [id, num] of Object.entries(catalog.nums)) {
		const own = !isRoomListId(id) && !Object.hasOwn(file?.numberingCatalog?.nums ?? {}, id);
		const next = own ? newNumId(catalog.nums, true) : id;
		nums[next] = own ? { ...num, id: next } : num;
		if (own) ids.set(Number(id), Number(next));
	}
	return ids.size ? withNumbers(model, replacing(ids), { ...catalog, nums }) : model;
}

/**
 * `model`, which `withSavedNumbers` handed out and a host may have changed, with the ids that its
 * lists have in `known`, the catalog of the document it goes back into.
 */
export function withKnownLists(
	model: DocumentModel,
	known: NumberingCatalog | undefined,
): DocumentModel {
	const { numberingCatalog: catalog } = model;
	if (!catalog || !known) return model;
	const ids = new Map<number, number>();
	const nums: Record<string, NumDefinition> = {};
	for (const [id, num] of Object.entries(catalog.nums)) {
		const { roomId, ...own } = num;
		const back =
			roomId !== undefined &&
			isRoomListId(roomId) &&
			Object.hasOwn(known.nums, roomId) &&
			!Object.hasOwn(nums, roomId);
		if (back) ids.set(Number(id), Number(roomId));
		nums[back ? roomId : id] = back ? { ...own, id: roomId } : num;
	}
	if (!ids.size && !known.shared) return model;
	return withNumbers(model, replacing(ids), {
		...catalog,
		nums,
		...(known.shared && { shared: true as const }),
	});
}
