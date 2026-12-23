// The numbers of the lists people make in a document they share. In the room such a list has an id
// drawn at random (`newNumId`), and keeps it everywhere: in the text, notes, headers and text boxes,
// in what is kept of an earlier format, on the clipboard and in undo. A file has small numbers, so a
// model that is saved or handed out gets them here, in the order of the ids: the same for all who
// have the same lists, whoever's came first.
import type { DocumentModel } from '../model';
import { newNumId } from '../numbering-editing';
import type { NumberingCatalog, NumDefinition } from '../numbering-model';
import { sharedNumbering, type ListSource } from './definition';
import { isInFile, isRoomList, undefinedListsOf } from './file-lists';
import { replacing, withNumbers, type Numbers } from './walk';

/** The largest number to count on from: a file can have any, and Word stays far below. */
const MAX_USUAL = 32_767;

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
	const ofRoom = (id: string) => isRoomList(file, id, catalog);
	const undefinedInFile = undefinedListsOf(file);
	const numbers = new Map<string, string>();
	return {
		file,
		catalog: catalog && withSmallNumbers(catalog, file, ofRoom, numbers),
		// One that nobody defined shows no marks here, but in a file its number can be that of another
		// list: 0 says there that it is none. Only what the file had stays as it was, and no list of a
		// room gets its number.
		numberOf(numId) {
			const id = String(numId);
			if (ofRoom(id)) return Number(numbers.get(id) ?? 0);
			return Object.hasOwn(catalog?.nums ?? {}, id) || undefinedInFile.has(id) ? numId : 0;
		},
		done: new WeakMap(),
	};
}

function withSmallNumbers(
	catalog: NumberingCatalog,
	file: ListSource | undefined,
	ofRoom: (id: string) => boolean,
	/** Gets the number of each list of the room. */
	numbers: Map<string, string>,
): NumberingCatalog {
	const { shared, ...rest } = catalog;
	const ids = Object.keys(catalog.nums).sort((a, b) => Number(a) - Number(b));
	if (!shared && !ids.some(ofRoom)) return catalog;
	const newNumber = freeNumbers([...ids.filter((id) => !ofRoom(id)), ...undefinedListsOf(file)], 1);
	const inFile = Object.keys(file?.numberingCatalog?.abstractNums ?? {});
	const definitions = new Map(inFile.map((id) => [id, id]));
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
	const { shared = [] } = sharedNumbering(catalog, file);
	const taken: Record<string, NumDefinition> = { ...catalog.nums };
	const ids = new Map<number, number>();
	const nums: Record<string, NumDefinition> = {};
	for (const [id, num] of Object.entries(catalog.nums)) {
		// Only a document that was shared before has lists of a room.
		const own = !isInFile(file, id) && !(catalog.shared && isRoomList(file, id, catalog));
		const next = own ? newNumId(taken, shared) : id;
		nums[next] = own ? { ...num, id: next } : num;
		if (!own) continue;
		taken[next] = num;
		ids.set(Number(id), Number(next));
	}
	return ids.size ? withNumbers(model, replacing(ids), { ...catalog, nums, shared }) : model;
}

/**
 * `model`, which `withSavedNumbers` handed out and a host may have changed, with the ids that its
 * lists have in `known`, the catalog of the document it goes back into. That was opened from `file`.
 */
export function withKnownLists(
	model: DocumentModel,
	known: NumberingCatalog | undefined,
	file?: ListSource,
): DocumentModel {
	const { numberingCatalog: catalog } = model;
	if (!catalog || !known) return model;
	const ids = new Map<number, number>();
	const nums: Record<string, NumDefinition> = {};
	for (const [id, num] of Object.entries(catalog.nums)) {
		const { roomId, ...own } = num;
		const back =
			roomId !== undefined &&
			isRoomList(file, roomId, known) &&
			Object.hasOwn(known.nums, roomId) &&
			!Object.hasOwn(nums, roomId);
		if (back) ids.set(Number(id), Number(roomId));
		nums[back ? roomId : id] = back ? { ...own, id: roomId } : num;
	}
	if (!ids.size && !known.shared) return model;
	return withNumbers(model, replacing(ids), {
		...catalog,
		nums,
		...(known.shared && { shared: known.shared }),
	});
}
