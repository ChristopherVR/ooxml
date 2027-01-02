/**
 * collaboration-layouts-session.ts: brings every layout the slides of a room are on into the file of
 * each page that lacks it, with its master and theme (`collaboration-layouts.ts` has the names).
 *
 * In the `pptx:parts` map, whoever gives a slide a layout says what it is (`l:<path in the room>`).
 * A page whose file has that layout, under any name, asks for nothing. Another one asks (`k:<id>`)
 * for the layout, and for the master if it lacks that as well, and somebody who has them answers
 * (`c:<id>`: the packed text, or only its size when it is too large for the room, 0 when it may not
 * be there at all). An earlier
 * release leaves all of this alone.
 *
 * Edits of a layout or master are not shared. Their author adds what the layout has become to the
 * description, so that the edited file counts as having the layout, like every other one.
 */
import { type LayoutIds, readLayoutText, readMasterText } from '../../core/carried/layout-chain';
import { readCarried } from '../../core/carried/format';
import { isPartDigest } from '../../core/carried/part-manifest';
import { LAYOUT_PART } from '../../core/carried/shared-layout';
import { digestOf } from '../../core/carried/chart-digest';
import type { AddLayout } from '../../core/utils/shared-model';
import type { LayoutEntry } from './collaboration-layouts';
import { OwnLayouts } from './collaboration-own-layouts';
import type { PartsViewer, RoomParts } from './collaboration-parts';
import { MAX_BUNDLE_BYTES, packPart, unpackPart } from './collaboration-parts-store';

const DESCRIBED = 'l:';
const WANTED = 'k:';
const CONTENT = 'c:';

/** As in `collaboration-parts-session.ts`. */
const STAND_IN_MS = 1500;
const GIVE_UP_MS = 15_000;
/** After this long the layout as it was before an edit will do. */
const OLDER_MS = 6000;
const MAX_ANSWERS = 5;
/** How often this page tries to put a layout into its file: the file can still be opening. */
const MAX_TRIES = 6;
const TRY_AGAIN_MS = 500;

const MAX_ENTRY_LENGTH = 4096;
/** How many edits of a layout its description tells of. */
const MAX_IDS = 8;
/** More layouts than this are on no slides of a real deck. */
const MAX_DESCRIBED = 400;

function readEntry(value: unknown): LayoutEntry | undefined {
	if (typeof value !== 'string' || value.length > MAX_ENTRY_LENGTH) return undefined;
	try {
		const { v, f, n, ids } = JSON.parse(value) as Record<string, unknown>;
		if (v !== 1 || !Array.isArray(ids) || ids.length === 0 || ids.length > MAX_IDS)
			return undefined;
		const read = (ids as unknown[]).map((pair): LayoutIds | undefined => {
			const [layout, master] = Array.isArray(pair) ? (pair as unknown[]) : [];
			return isPartDigest(layout) && isPartDigest(master) ? { layout, master } : undefined;
		});
		if (!read.every((pair) => pair !== undefined)) return undefined;
		return {
			ids: read as LayoutIds[],
			...(typeof f === 'string' && { file: f }),
			...(typeof n === 'string' && { name: n }),
		};
	} catch {
		return undefined;
	}
}

const writeEntry = ({ file, name, ids }: LayoutEntry): string =>
	JSON.stringify({
		v: 1,
		...(file !== undefined && file.length <= 256 && { f: file }),
		...(name && name.length <= 256 && { n: name }),
		ids: ids.slice(-MAX_IDS).map(({ layout, master }) => [layout, master]),
	});

/** The paths the room has for the slides, each with the files its slides are from. */
function pathsInUse({ layouts, slides }: RoomParts): Map<string, Set<string | undefined>> {
	const paths = new Map<string, Set<string | undefined>>();
	for (const { id, packageFingerprint } of slides) {
		const path = layouts.shown.get(id)?.room;
		if (path === undefined || !LAYOUT_PART.test(path)) continue;
		if (!paths.has(path) && paths.size >= MAX_DESCRIBED) break;
		paths.set(path, (paths.get(path) ?? new Set()).add(packageFingerprint));
	}
	return paths;
}

/** Take in what the room says about the layouts of its slides. */
export function readLayoutEntries(room: RoomParts): void {
	const { described, local } = room.layouts;
	described.clear();
	for (const [path, files] of pathsInUse(room)) {
		const entry = readEntry(room.map().get(DESCRIBED + path));
		// A client of an earlier release can have opened another file here, without a word about this.
		const isOfSlides = entry?.file === undefined || files.has(entry.file) || files.has(undefined);
		if (entry && isOfSlides) described.set(path, entry);
	}
	for (const path of local.keys())
		// The name this page has for a layout of its own stays until the room has a word about it.
		if (!described.has(path) && !room.layouts.brought.has(path)) local.delete(path);
}

/** The layout in this page's file that the room describes as `entry`, under any name. */
async function findHere(
	own: OwnLayouts,
	path: string,
	{ ids, name }: LayoutEntry,
	before: string | undefined,
): Promise<string | undefined> {
	for (const part of [before, path])
		if (part !== undefined && own.has(part) && (await own.isOneOf(part, ids))) return part;
	for (const [part, known] of own.source.deck.layouts)
		if (own.has(part) && ids.some(({ layout }) => known.has(layout))) return part;
	for (const part of own.parts())
		if ((name === undefined || (await own.nameOf(part)) === name) && (await own.isOneOf(part, ids)))
			return part;
	return undefined;
}

/** Entries that are not what they were sent as. */
const wrong = new WeakSet<Uint8Array>();

function contentOf(room: RoomParts, id: string): string | undefined {
	const entry = room.map().get(CONTENT + id);
	const isText = entry instanceof Uint8Array && entry.length <= MAX_BUNDLE_BYTES;
	return isText && !wrong.has(entry) ? unpackPart(entry) : undefined;
}

/** The texts of `ids` in the room; of the master an empty one when the file has it. */
async function textsInRoom(room: RoomParts, own: OwnLayouts, ids: LayoutIds) {
	const layoutText = contentOf(room, ids.layout);
	if (!layoutText) return undefined;
	const masterText = (await own.hasMaster(ids.master)) ? '' : contentOf(room, ids.master);
	return masterText === undefined ? undefined : { ...ids, layoutText, masterText };
}

/** Puts layouts from the room into this page's file. */
export interface LayoutTaker {
	/** May give nothing now and put it there later. */
	readonly add: AddLayout;
	/** Whether `part` came into the file after it was last looked at. */
	readonly isAdded: (part: string) => boolean;
	/** Whether there is no use in trying the layout with this id now. */
	readonly isBusy: (id: string) => boolean;
}

/**
 * Find the layouts the room describes in this page's file, and put those into it that the room has
 * the content of. Returns whether a slide gets another path by it.
 */
export async function resolveLayouts(
	room: RoomParts,
	own: OwnLayouts,
	{ add, isAdded, isBusy }: LayoutTaker,
): Promise<boolean> {
	const { described, local, missing, renamed } = room.layouts;
	let isChanged = false;
	for (const [path, entry] of [...described]) {
		if (isAdded(local.get(path) ?? '')) continue;
		let here = await findHere(own, path, entry, local.get(path));
		for (const ids of here === undefined ? [...entry.ids].reverse() : []) {
			if (here !== undefined || isBusy(ids.layout)) continue;
			const texts = await textsInRoom(room, own, ids);
			here = texts && (await add(texts));
		}
		if (described.get(path) !== entry) continue;
		if (here !== path && own.has(path)) {
			const ids = await own.idsOf(path);
			const id = (ids?.layout ?? digestOf(path)).slice(0, 16);
			renamed.set(path, `ppt/slideLayouts/shared-${id}.xml`);
		} else renamed.delete(path);
		if (here !== undefined) missing.delete(path);
		if ((local.get(path) ?? path) !== (here ?? path)) isChanged = true;
		if (here === undefined) local.delete(path);
		else local.set(path, here);
	}
	return isChanged;
}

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
	const since = new Map<string, number>();
	const asked = new Map<string, number>();
	const answers = new Map<string, number>();
	const tries = new Map<string, number>();
	const adding = new Set<string>();
	const retried = new Set<string>();

	/** Say what the layouts this page gave slides are, and what those it edited have become. */
	async function describe(own: OwnLayouts): Promise<void> {
		const entries = new Map<string, LayoutEntry>();
		for (const path of [...layouts.brought]) {
			const part = layouts.local.get(path) ?? path;
			const ids = LAYOUT_PART.test(path) ? await own.idsOf(part) : undefined;
			layouts.brought.delete(path);
			const slides = room.slides.filter(({ id }) => layouts.shown.get(id)?.room === path);
			if (!ids || layouts.described.has(path) || slides.length === 0) continue;
			const file = slides.find((slide) => slide.packageFingerprint)?.packageFingerprint;
			entries.set(path, { file, name: await own.nameOf(part), ids: [ids] });
		}
		for (const [path, entry] of layouts.described) {
			const part = layouts.local.get(path);
			const ids = part === undefined ? undefined : await own.idsOf(part);
			if (ids && !entry.ids.some(({ layout }) => layout === ids.layout))
				entries.set(path, { ...entry, ids: [...entry.ids, ids].slice(-MAX_IDS) });
		}
		if (entries.size === 0 || isDisposed()) return;
		for (const [path, entry] of entries) {
			const { layout, master } = entry.ids.at(-1)!;
			mine.add(layout).add(master);
			layouts.described.set(path, entry);
			if (!layouts.local.has(path)) layouts.local.set(path, path);
		}
		write(() =>
			entries.forEach((entry, path) => room.map().set(DESCRIBED + path, writeEntry(entry))),
		);
	}

	/** Between two saves of the file: the pass goes on, and another one finds the layout there. */
	const add: AddLayout = async (texts) => {
		const count = tries.get(texts.layout) ?? 0;
		if (!viewer.addLayout) return undefined;
		tries.set(texts.layout, count + 1);
		const isRight =
			(await readLayoutText(texts.layoutText, texts)) &&
			(texts.masterText === '' || (await readMasterText(texts.masterText, texts.master)));
		if (!isRight) {
			// Somebody else can still have the right one.
			for (const id of [texts.layout, texts.master]) {
				const entry = room.map().get(CONTENT + id);
				if (entry instanceof Uint8Array) wrong.add(entry);
			}
			schedule(0);
			return undefined;
		}
		adding.add(texts.layout);
		void viewer
			.addLayout(texts)
			.catch(() => undefined)
			.then((part) => {
				adding.delete(texts.layout);
				if (part === undefined) schedule(TRY_AGAIN_MS * 2 ** count);
				// The slides of all of them change at once.
				else if (adding.size === 0) schedule(0);
			});
		return undefined;
	};

	const isBusy = (id: string): boolean => adding.has(id) || (tries.get(id) ?? 0) >= MAX_TRIES;
	const taker: LayoutTaker = { add, isAdded: () => false, isBusy };

	/** Ask for the layouts this file lacks, and note those nobody sends. */
	async function ask(own: OwnLayouts): Promise<void> {
		const wanted = new Set<string>();
		for (const [path, { ids }] of layouts.described) {
			if (layouts.local.has(path)) continue;
			const start = since.get(path) ?? Date.now();
			since.set(path, start);
			const waited = Date.now() - start;
			const last = ids.at(-1)!;
			const isAdding = ids.some(({ layout }) => adding.has(layout));
			const sizes = [last.layout, last.master].map((id) => room.map().get(CONTENT + id));
			const needs = sizes.reduce<number>(
				(sum, size) => sum + (typeof size === 'number' ? size : 0),
				0,
			);
			// Once more when the room got space since.
			const isTooLarge =
				sizes.includes(0) ||
				(needs > 0 && (needs > (media.space()?.left ?? Infinity) || retried.has(path)));
			if (needs > 0) retried.add(path);
			if (isTooLarge || (waited >= GIVE_UP_MS && !isAdding)) {
				layouts.missing.set(path, isTooLarge);
				continue;
			}
			schedule((waited < OLDER_MS ? OLDER_MS : GIVE_UP_MS) - waited + 1);
			for (const { layout, master } of waited < OLDER_MS ? [last] : ids) {
				if (isBusy(layout)) continue;
				if (!contentOf(room, layout)) wanted.add(layout);
				if (!contentOf(room, master) && !(await own.hasMaster(master))) wanted.add(master);
			}
		}
		const open = [...wanted].filter((id) => room.map().get(WANTED + id) === undefined);
		if (viewer.mayWrite && open.length > 0 && !isDisposed())
			write(() => open.forEach((id) => room.map().set(WANTED + id, 1)));
	}

	/** Remove content nobody needs any more, or that somebody can ask for again. */
	function makeSpace(known: ReadonlyMap<string, LayoutIds>): void {
		const unused: string[] = [];
		room.map().forEach((_value, key) => {
			if (key.startsWith(CONTENT) && !known.has(key.slice(2))) unused.push(key);
		});
		if (unused.length > 0) write(() => unused.forEach((key) => room.map().delete(key)));
	}

	async function answer(own: OwnLayouts): Promise<void> {
		const open: string[] = [];
		room.map().forEach((_value, key) => {
			if (key.startsWith(WANTED)) open.push(key.slice(2));
		});
		/** By the id of a layout or master the slides are on. */
		const known = new Map(
			[...layouts.described.values()].flatMap(({ ids }) =>
				ids.flatMap((pair) => [[pair.layout, pair] as const, [pair.master, pair] as const]),
			),
		);
		for (const id of open) {
			const ids = known.get(id);
			const times = answers.get(id) ?? 0;
			if (!ids || times >= MAX_ANSWERS) continue;
			const first = asked.get(id) ?? Date.now();
			asked.set(id, first);
			const wait = mine.has(id) ? 0 : first + STAND_IN_MS * (1 + Math.random()) - Date.now();
			if (wait > 0) {
				schedule(wait);
				continue;
			}
			// Before an edit it was as the file is remembered.
			const files = [own, ...room.deck.files.map(({ source }) => new OwnLayouts(source))];
			let text: string | undefined;
			for (const file of files) {
				const texts = text === undefined ? await file.textsOf(id) : undefined;
				if (texts) text = id === texts.layout ? texts.layoutText : texts.masterText;
			}
			if (isDisposed()) return;
			if (text === undefined) continue;
			answers.set(id, times + 1);
			const there = contentOf(room, id);
			const isThere =
				there !== undefined &&
				(id === ids.layout ? await readLayoutText(there, ids) : await readMasterText(there, id));
			if (isDisposed()) return;
			// Such a room keeps pictures with the host alone.
			const isKeptOut = media.requiresHostStorage() && hasPictures(text);
			const bytes = isThere || isKeptOut ? undefined : packPart(text);
			const isFull = (): boolean => (bytes?.length ?? 0) > (media.space()?.left ?? Infinity);
			if (isFull()) makeSpace(known);
			write(() => {
				if (isKeptOut) room.map().set(CONTENT + id, 0);
				if (bytes) {
					room.map().delete(CONTENT + id);
					room.map().set(CONTENT + id, isFull() ? bytes.length : bytes);
				}
				room.map().delete(WANTED + id);
			});
		}
	}

	return async () => {
		const source = viewer.source();
		readLayoutEntries(room);
		if (!source) return;
		const own = new OwnLayouts(source);
		if (await resolveLayouts(room, own, taker)) media.readAgain();
		if (isDisposed()) return;
		if (viewer.mayWrite) await describe(own);
		await ask(own);
		if (viewer.mayWrite && !isDisposed()) await answer(own);
	};
}
