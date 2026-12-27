/** word-versions.ts: which notes are about the same word, and whose version of it stays. */
import type { Range, YId } from './text-units';
import type { WordNote } from './word-notes';

/** A note with where it comes from. */
export interface Version {
	readonly note: WordNote;
	/** The notes it stands for, the first one first. */
	readonly path: readonly WordNote[];
	/** The letters that none of those wrote. */
	readonly roots: readonly Range[];
}

/** How far back a word that is changed again and again is followed. */
const MAX_PATH = 200;

const compareIds = (a: YId, b: YId): number => a.client - b.client || a.clock - b.clock;

/** The first of `list`, which is in order and does not overlap, that has a letter of `range`. */
function findIn(list: readonly WordNote[], { clock, length }: Range): WordNote | undefined {
	let [low, high] = [0, list.length];
	while (low < high) {
		const middle = (low + high) >> 1;
		if (list[middle]!.clock + list[middle]!.length <= clock) {
			low = middle + 1;
		} else {
			high = middle;
		}
	}
	const found = list[low];
	return found && found.clock < clock + length ? found : undefined;
}

const found = new WeakMap<readonly WordNote[], readonly Version[]>();

/** The versions in `notes`, in the order of their letters. A list is only looked at once. */
export function versionsOf(notes: readonly WordNote[]): readonly Version[] {
	const versions = found.get(notes) ?? findVersions(notes);
	found.set(notes, versions);
	return versions;
}

function findVersions(notes: readonly WordNote[]): Version[] {
	const written = notes
		.filter(({ kind, length }) => length > 0 && kind !== 'edge' && kind !== 'typing')
		.sort(compareIds);
	const byClient = new Map<number, WordNote[]>();
	for (const note of written) {
		const list = byClient.get(note.client);
		if (list) {
			list.push(note);
		} else {
			byClient.set(note.client, [note]);
		}
	}
	/** What each note was made of: another one, or letters without any. */
	const sources = new Map(
		written.map((note) => [
			note,
			note.targets.map((range) => {
				const found = findIn(byClient.get(range.client) ?? [], range);
				return found && found !== note ? found : range;
			}),
		]),
	);
	return written.map((note) => {
		const path = [note];
		const seen = new Set(path);
		const roots: Range[] = [];
		// All the words it stands for count; the first of each says who was first.
		const open = [note];
		for (let next = 0; next < open.length && seen.size < MAX_PATH; next++) {
			const item = open[next]!;
			let isFirst = path[0] === item;
			for (const source of sources.get(item)!) {
				if (!('kind' in source)) {
					roots.push(source);
				} else if (!seen.has(source as WordNote)) {
					const parent = source as WordNote;
					seen.add(parent);
					open.push(parent);
					if (isFirst) {
						path.unshift(parent);
						isFirst = false;
					}
				}
			}
		}
		return { note, path, roots };
	});
}

/** Whose version stays: the same answer for two versions whatever later ones came of them. */
export function compareVersions(a: Version, b: Version): number {
	for (let index = 0; ; index++) {
		const [one, other] = [a.path[index], b.path[index]];
		if (!one || !other) {
			return b.path.length - a.path.length;
		}
		if (one !== other) {
			// What is only put back loses against what somebody wrote.
			const undone = Number(one.kind === 'undone') - Number(other.kind === 'undone');
			return undone || compareIds(one, other);
		}
	}
}
