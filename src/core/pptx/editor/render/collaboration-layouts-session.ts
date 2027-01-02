/**
 * collaboration-layouts-session.ts: brings every layout the slides of a room are on into the file of
 * each page that lacks it, with its master and theme (`collaboration-layouts.ts` has the names).
 *
 * In the `pptx:parts` map, whoever gives a slide a layout says what it is (`l:<path in the room>`).
 * A page whose file has that layout, under any name, asks for nothing. Another one asks (`k:<id>`)
 * for the layout, and for the master if it lacks that as well, and somebody who has them answers
 * (`c:<id>`: the packed text, or only its size when it is too large for the room, 0 when it may not
 * be there at all). An earlier release leaves all of this alone.
 *
 * Edits of a layout or master are not shared. Their author adds what the layout has become to the
 * description, so that the edited file counts as having the layout, like every other one.
 */
import { type LayoutIds, readLayoutText, readMasterText } from '../../core/carried/layout-chain';
import { readCarried } from '../../core/carried/format';
import type { AddLayout } from '../../core/utils/shared-model';
import { DESCRIBED, type LayoutEntry, pathHere } from './collaboration-layouts';
import { renameDisputed } from './collaboration-layouts-disputed';
import {
	CONTENT,
	isContentThere,
	layoutsInUse,
	type LayoutTaker,
	MAX_IDS,
	mayUnpack,
	newEntry,
	noteWrong,
	readEntry,
	readLayoutEntries,
	resolveLayouts,
	tidyLayoutEntries,
} from './collaboration-layouts-store';
import { type OwnLayouts, ownLayoutsOf } from './collaboration-own-layouts';
import type { PartsViewer, RoomParts } from './collaboration-parts';
import { packPart } from './collaboration-parts-store';

const WANTED = 'k:';

/** As in `collaboration-parts-session.ts`. */
const STAND_IN_MS = 1500;
const GIVE_UP_MS = 15_000;
/** After this long the layout as it was before an edit will do. */
const OLDER_MS = 6000;
/** How often this page answers for one layout, and for how many it looks in one pass. */
const MAX_ANSWERS = 5;
const MAX_ASKS = 64;
const PAUSE_MS = 300;
/** How often this page asks again for one that was too large before, when the room has space. */
const MAX_RETRIES = 3;
/** When this page tries again to put a layout into its file, which can still be opening. */
const TRY_AGAIN_MS = 500;
const MAX_WAIT_MS = 30_000;

const hasPictures = (text: string): boolean =>
	[...(readCarried(text)?.parts.keys() ?? [])].some((part) => !part.endsWith('.xml'));

interface SessionTools {
	readonly write: (change: () => void) => void;
	readonly schedule: (delay: number) => void;
	readonly isDisposed: () => boolean;
}

/** The part of a pass (`collaboration-parts-session.ts`) that is about layouts. */
export function createLayoutsPass(
	room: RoomParts,
	viewer: PartsViewer,
	{ write, schedule, isDisposed }: SessionTools,
): () => Promise<void> {
	const { layouts, media } = room;
	/** What this page described, whose content it gives at once. */
	const mine = new Set<string>();
	/** What it said of each path first, and what it added to a description last. */
	const first = new Map<string, string>();
	const latest = new Map<string, string>();
	/** What its file had of each path when it came. */
	const before = new Map<string, string>();
	const since = new Map<string, number>();
	const asked = new Map<string, number>();
	const answers = new Map<string, number>();
	/** What this page looked for in vain, with how many layouts its file had then. */
	const unknown = new Map<string, number>();
	const tries = new Map<string, { count: number; next: number }>();
	const adding = new Set<string>();
	const retries = new Map<string, number>();

	/** Say what the layouts this page gave slides are, and what those it edited have become. */
	async function describe(own: OwnLayouts): Promise<void> {
		const entries = new Map<string, LayoutEntry>();
		const inUse = layoutsInUse(room);
		for (const [path, text] of [...layouts.brought]) {
			const part = layouts.local.get(path);
			const known = readEntry(text);
			if (known) entries.set(path, known);
			if (!inUse.has(path) || part === undefined) continue;
			const ids = await own.idsOf(part);
			if (!ids || !layouts.brought.has(path)) continue;
			// Its path in the file of whoever started the room can get another meaning with another file.
			const { fingerprint: file } = own.source;
			const isPlain = path === part && inUse.get(path)!.has(file);
			entries.set(
				path,
				newEntry({
					ids: [ids],
					name: await own.nameOf(part),
					...(isPlain && { file, made: await own.made() }),
				}),
			);
			first.set(path, ids.layout);
		}
		for (const [path, entry] of layouts.described) {
			const part = layouts.local.get(path);
			const ids = part === undefined || !inUse.has(path) ? undefined : await own.idsOf(part);
			if (!ids) continue;
			if (entry.ids.some(({ layout }) => layout === ids.layout)) {
				if (!latest.has(path)) before.set(path, ids.layout);
				continue;
			}
			// How it was first is what everybody knows it by. Each page has one more place, so that what
			// people add does not push out what others did. Once all are taken, it gets that of the form
			// its own file had before.
			const without = (list: readonly LayoutIds[], id: string | undefined): readonly LayoutIds[] =>
				list.filter(({ layout }, index) => index === 0 || layout !== id);
			let others = without(entry.ids, latest.get(path));
			if (others.length >= MAX_IDS) others = without(others, before.get(path));
			if (others.length >= MAX_IDS) continue;
			latest.set(path, ids.layout);
			entries.set(path, newEntry({ ...entry, ids: [...others, ids] }));
		}
		if (entries.size === 0 || isDisposed()) return;
		for (const [path, entry] of entries) {
			const { layout, master } = entry.ids.at(-1)!;
			if (layouts.local.has(path)) mine.add(layout).add(master);
			layouts.brought.delete(path);
			layouts.described.set(path, entry);
		}
		write(() => entries.forEach(({ text }, path) => room.map().set(DESCRIBED + path, text)));
	}

	/** Between two saves of the file: the pass goes on, and another one finds the layout there. */
	const add: AddLayout = async (texts) => {
		const { layout, master, layoutText, masterText } = texts;
		if (!viewer.addLayout) return undefined;
		const count = (tries.get(layout)?.count ?? 0) + 1;
		const wait = Math.min(TRY_AGAIN_MS * 2 ** (count - 1), MAX_WAIT_MS);
		tries.set(layout, { count, next: Date.now() + wait });
		const isLayout = (await readLayoutText(layoutText, texts)) !== undefined;
		const isMaster = masterText === '' || (await readMasterText(masterText, master)) !== undefined;
		if (!isLayout || !isMaster) {
			// Somebody else can still have the right one.
			if (!isLayout) noteWrong(room, layout);
			if (!isMaster) noteWrong(room, master);
			tries.delete(layout);
			schedule(0);
			return undefined;
		}
		adding.add(layout);
		void viewer
			.addLayout(texts)
			.catch(() => undefined)
			.then((part) => {
				adding.delete(layout);
				if (part === undefined) schedule(wait);
				// The slides of all of them change at once.
				else if (adding.size === 0) schedule(0);
			});
		return undefined;
	};

	const isBusy = (id: string): boolean => adding.has(id) || Date.now() < (tries.get(id)?.next ?? 0);
	const taker: LayoutTaker = { add, isAdded: () => false, isBusy };

	/** Read the slides again that have another layout here by now than they are shown with. */
	function showAgain(): void {
		let isChanged = false;
		for (const path of layoutsInUse(room).keys()) {
			const now = pathHere(layouts, path);
			if ((layouts.shown.get(path) ?? now) === now) continue;
			layouts.shown.set(path, now);
			isChanged = true;
		}
		if (isChanged) media.readAgain();
	}

	/** Ask for the layouts this file lacks, and note those nobody sends. */
	async function ask(own: OwnLayouts): Promise<void> {
		const wanted = new Set<string>();
		const inUse = layoutsInUse(room);
		let space: number | undefined;
		for (const [path, { ids: all }] of layouts.described) {
			if (layouts.local.has(path) || !inUse.has(path)) continue;
			const ids = all.filter(({ master }) => master !== '');
			const last = ids.at(-1);
			if (!last) {
				layouts.missing.set(path, false);
				continue;
			}
			const start = since.get(path) ?? Date.now();
			since.set(path, start);
			const waited = Date.now() - start;
			const isAdding = ids.some(({ layout }) => adding.has(layout));
			const sizes = [last.layout, last.master].flatMap((id) => {
				const size = room.map().get(CONTENT + id);
				return typeof size === 'number' ? size : [];
			});
			const needs = sizes.reduce((sum, size) => sum + size, 0);
			const times = retries.get(path) ?? 0;
			// It may not be there at all, or there was no space for it: that can have changed.
			const isOut = sizes.includes(0)
				? media.requiresHostStorage()
				: needs > 0 && needs > (space ??= media.space()?.left ?? Infinity);
			const isTooLarge =
				(sizes.length > 0 && (isOut || times >= MAX_RETRIES)) ||
				(!isAdding && !mayUnpack(own.source));
			if (isTooLarge || (waited >= GIVE_UP_MS && !isAdding)) {
				layouts.missing.set(path, isTooLarge);
				if (isTooLarge) continue;
			} else schedule((waited < OLDER_MS ? OLDER_MS : GIVE_UP_MS) - waited + 1);
			let isAsking = false;
			for (const { layout, master } of waited < OLDER_MS ? [last] : ids) {
				if (isBusy(layout)) continue;
				const lacks = [layout, ...((await own.hasMaster(master)) ? [] : [master])];
				for (const id of lacks) if (!isContentThere(room, id)) wanted.add(id);
				isAsking ||= lacks.some(
					(id) =>
						typeof room.map().get(CONTENT + id) === 'number' &&
						room.map().get(WANTED + id) === undefined,
				);
			}
			if (isAsking) retries.set(path, times + 1);
		}
		const open = [...wanted].filter((id) => room.map().get(WANTED + id) === undefined);
		if (viewer.mayWrite && open.length > 0 && !isDisposed())
			write(() => open.forEach((id) => room.map().set(WANTED + id, 1)));
	}

	/** Remove the content of layouts no slide is on any more. */
	function makeSpace(known: ReadonlySet<string>): void {
		const unused: string[] = [];
		room.map().forEach((_value, key) => {
			if (key.startsWith(CONTENT) && !known.has(key.slice(2))) unused.push(key);
		});
		if (unused.length > 0) write(() => unused.forEach((key) => room.map().delete(key)));
	}

	async function answer(own: OwnLayouts): Promise<void> {
		/** The layouts and masters the slides are on. */
		const known = new Set(
			[...layouts.described.values()].flatMap(({ ids }) =>
				ids.flatMap(({ layout, master }) => (master === '' ? [] : [layout, master])),
			),
		);
		const count = own.parts().length;
		const open: string[] = [];
		room.map().forEach((_value, key) => {
			const id = key.slice(2);
			if (!key.startsWith(WANTED) || !known.has(id) || unknown.get(id) === count) return;
			if ((answers.get(id) ?? 0) < MAX_ANSWERS) open.push(id);
		});
		if (open.length > MAX_ASKS) schedule(PAUSE_MS);
		// Before an edit it was as the file is remembered.
		const files = [own, ...room.deck.files.map(({ source }) => ownLayoutsOf(source))];
		for (const id of open.slice(0, MAX_ASKS)) {
			const start = asked.get(id) ?? Date.now();
			asked.set(id, start);
			const wait = mine.has(id) ? 0 : start + STAND_IN_MS * (1 + Math.random()) - Date.now();
			if (wait > 0) {
				schedule(wait);
				continue;
			}
			let text: string | undefined;
			for (const file of files) {
				const texts = text === undefined ? await file.textsOf(id) : undefined;
				if (texts) text = id === texts.layout ? texts.layoutText : texts.masterText;
			}
			if (isDisposed()) return;
			if (text === undefined) {
				unknown.set(id, count);
				continue;
			}
			answers.set(id, (answers.get(id) ?? 0) + 1);
			// Such a room keeps pictures with the host alone.
			const isKeptOut = media.requiresHostStorage() && hasPictures(text);
			const bytes = isKeptOut ? undefined : packPart(text);
			const isThere = bytes !== undefined && isSame(room.map().get(CONTENT + id), bytes);
			const isFull = (): boolean => (bytes?.length ?? 0) > (media.space()?.left ?? Infinity);
			if (!isThere && isFull()) makeSpace(known);
			write(() => {
				if (!isThere) {
					room.map().delete(CONTENT + id);
					room.map().set(CONTENT + id, bytes && !isFull() ? bytes : (bytes?.length ?? 0));
				}
				room.map().delete(WANTED + id);
			});
		}
	}

	return async () => {
		const source = viewer.source();
		readLayoutEntries(room);
		if (!source) return;
		const own = ownLayoutsOf(source);
		if (viewer.mayWrite) renameDisputed(room, first, write);
		if (viewer.mayWrite) tidyLayoutEntries(room, write);
		const inUse = [...layoutsInUse(room).keys()];
		await resolveLayouts(room, own, taker);
		if (isDisposed()) return;
		for (const path of inUse) layouts.looked.add(path);
		if (viewer.mayWrite) await describe(own);
		showAgain();
		await ask(own);
		if (viewer.mayWrite && !isDisposed()) await answer(own);
	};
}

/** Whether the room has just these bytes: then whoever asks can make nothing of them, or is late. */
const isSame = (entry: unknown, bytes: Uint8Array): boolean =>
	entry instanceof Uint8Array &&
	entry.length === bytes.length &&
	entry.every((byte, index) => byte === bytes[index]);
