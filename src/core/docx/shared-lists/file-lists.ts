// The lists of the file that everybody in a room opened. A file can use any number, also one that a
// room could draw, and its text can name a list that it does not define. Both are told from the lists
// of the room by what was in the file when it was opened, which is the same for everybody.
import { canBeRoomList } from '../numbering-editing';
import type { NumberingCatalog } from '../numbering-model';
import type { ListSource } from './definition';
import { namedLists } from './walk';

const NONE: ReadonlySet<string> = new Set();
const undefinedLists = new WeakMap<ListSource, ReadonlySet<string>>();

/** The ids that the text or the styles of `file` name and its catalog does not define. */
export function undefinedListsOf(file: ListSource | undefined): ReadonlySet<string> {
	if (!file) return NONE;
	let ids = undefinedLists.get(file);
	if (!ids) {
		const { nums = {} } = file.numberingCatalog ?? {};
		// Zero is no list.
		const named = [...namedLists(file)].filter((id) => id !== 0).map(String);
		ids = new Set(named.filter((id) => !Object.hasOwn(nums, id)));
		undefinedLists.set(file, ids);
	}
	return ids;
}

/** Whether `file` defines the list `id`. */
export const isInFile = (file: ListSource | undefined, id: string): boolean =>
	Object.hasOwn(file?.numberingCatalog?.nums ?? {}, id);

/**
 * Whether `id` is of a list made in a room, for those in it who opened `file`. One that the file only
 * names is too when `catalog`, that of the document in the room, defines it: version 3.0.0 saves the
 * lists of a room like that.
 */
export const isRoomList = (
	file: ListSource | undefined,
	id: string,
	catalog?: NumberingCatalog | undefined,
): boolean =>
	canBeRoomList(id) &&
	!isInFile(file, id) &&
	(Object.hasOwn(catalog?.nums ?? {}, id) || !undefinedListsOf(file).has(id));
