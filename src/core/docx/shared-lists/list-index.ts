// The lists of a room by the number their paragraphs name. A list is stored under its number and its
// maker, so two that people apart gave one number are both there. The first of them by maker keeps
// the number, for everybody; each other one gets a home, a number that follows from its key, and is
// in the room under that too.
import {
	isSharedListId,
	readSharedList,
	sharedListText,
	type ListSource,
	type SharedListDefinition,
} from './definition';

/** `number.maker`; a home adds the number its list had before: `number.maker-before`. */
const KEY = /^([1-9]\d{0,9})\.(\d{1,10}(?:-[1-9]\d{0,9}){0,8})$/;
/** Where homes are looked for first: the numbers that lists of a shared document get. */
const MAX_HOME = 32_767;

export interface RoomList extends SharedListDefinition {
	readonly key: string;
	readonly numId: string;
	/** The client id of its maker, with the numbers the list had before. */
	readonly maker: string;
	readonly text: string;
}

function numberOf(key: string): number {
	let hash = 0;
	for (let index = 0; index < key.length; index++)
		hash = (Math.imul(hash, 31) + key.charCodeAt(index)) | 0;
	return ((hash >>> 0) % MAX_HOME) + 1;
}

const add = <K>(
	map: Map<K, RoomList[]>,
	key: K,
	list: RoomList,
	before: (a: RoomList) => boolean,
) => {
	const lists = map.get(key) ?? [];
	const at = lists.findIndex((other) => !before(other));
	lists.splice(at < 0 ? lists.length : at, 0, list);
	map.set(key, lists);
};
const drop = <K>(map: Map<K, RoomList[]>, key: K, list: RoomList) => {
	map.set(key, map.get(key)?.filter((other) => other !== list) ?? []);
};

export class RoomListIndex {
	/** Changes with every list that comes in. */
	version = 0;
	private readonly byKey = new Map<string, RoomList>();
	/** In the order that decides who keeps the number. */
	private readonly byNumber = new Map<string, RoomList[]>();
	private readonly byMaker = new Map<string, RoomList[]>();

	constructor(
		/** The file everybody loaded: its lists keep their numbers. */
		private readonly file: ListSource | undefined,
		/** The most lists it takes in. */
		private readonly most: number,
	) {}

	/** Takes in what the room has under `key`; the list, when it is a new one. */
	take(key: string, text: unknown): RoomList | undefined {
		const known = this.byKey.get(key);
		if (known ? known.text === text : this.byKey.size >= this.most) return undefined;
		const [, numId, maker] = KEY.exec(key) ?? [];
		if (!numId || !maker || !isSharedListId(numId)) return undefined;
		const definition = readSharedList(text);
		if (!definition) return undefined;
		const list: RoomList = { ...definition, key, numId, maker, text: text as string };
		if (known) {
			drop(this.byNumber, numId, known);
			drop(this.byMaker, maker, known);
		}
		this.byKey.set(key, list);
		add(this.byNumber, numId, list, (other) => other.maker < maker);
		add(this.byMaker, maker, list, (other) => Number(other.numId) < Number(numId));
		this.version++;
		return list;
	}

	named(key: unknown): RoomList | undefined {
		return typeof key === 'string' ? this.byKey.get(key) : undefined;
	}

	numbers(): Iterable<string> {
		return this.byNumber.keys();
	}

	at(numId: string): readonly RoomList[] {
		return this.byNumber.get(numId) ?? [];
	}

	inFile(numId: string): boolean {
		return Object.hasOwn(this.file?.numberingCatalog?.nums ?? {}, numId);
	}

	/** The room's list that `numId` stands for; undefined for a number of the file. */
	winner(numId: string): RoomList | undefined {
		return this.inFile(numId) ? undefined : this.at(numId)[0];
	}

	/** The lists that cannot keep the number `numId`. */
	losers(numId: string): readonly RoomList[] {
		const lists = this.at(numId);
		if (!lists.length || !this.inFile(numId)) return lists.slice(1);
		const own = sharedListText(this.file!.numberingCatalog, numId);
		return lists.filter(({ text }) => text !== own);
	}

	/** The same list under its next number, if it was given one. */
	home(list: RoomList): RoomList | undefined {
		return this.byMaker.get(`${list.maker}-${list.numId}`)?.find(({ text }) => text === list.text);
	}

	/** The number that stands for `list`; undefined while it has none. */
	place(list: RoomList | undefined): string | undefined {
		// Ends: each home has one more number in its maker, and a key holds nine at most.
		for (let next = list; next; next = this.home(next))
			if (this.winner(next.numId) === next) return next.numId;
		return undefined;
	}

	/** The key for a home of `list`, the same for all who know the same lists. */
	homeKey(list: RoomList): string | undefined {
		let numId = numberOf(list.key);
		while (this.at(String(numId)).length || this.inFile(String(numId))) numId++;
		const key = `${numId}.${list.maker}-${list.numId}`;
		return KEY.test(key) ? key : undefined;
	}
}

/** The key under which its maker put the list of `key` in the room first. */
export function firstKey({ numId, maker }: RoomList): string {
	const [client, first] = maker.split('-');
	return `${first ?? numId}.${client}`;
}
