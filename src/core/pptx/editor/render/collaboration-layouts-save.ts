/**
 * collaboration-layouts-save.ts: the layouts of the slides of a shared deck that is being saved.
 *
 * Each slide goes on its own layout, which is put into the file first when it lacks that. Only one
 * that nobody could send is replaced, by the layout of this file with the same name, and that is
 * told.
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import type { ElementCopySource } from '../../core/carried/copy-source';
import { layoutInFile, LAYOUT_PART, plainLayoutName } from '../../core/carried/shared-layout';
import type { AddLayout } from '../../core/utils/shared-model';
import { readRoomLayoutName } from './collaboration-layout-names';
import { isNewLayoutName, type LayoutEntry } from './collaboration-layouts';
import { type LayoutTaker, readLayoutEntries, resolveLayouts } from './collaboration-layouts-store';
import { ownLayoutsOf } from './collaboration-own-layouts';
import type { DeckParts, RoomParts } from './collaboration-parts';

/** In no file, so that the name decides. */
const NOWHERE = 'ppt/slideLayouts/-.xml';

const DESCRIBED_MS = 1500;

/** Of a slide that is saved on another layout than its own. */
export interface LayoutLeftOut {
	readonly slide: PptxSlide;
	readonly index: number;
	readonly tooLarge: boolean;
	/** Whether the file of the session can have the layout while this file has none at its path. */
	readonly isElsewhere: boolean;
}

export interface LayoutsForSave {
	/** Take in what the rooms have by now. */
	look: () => Promise<void>;
	/** Whether a layout can still come. */
	isWaiting: () => boolean;
	/** Give the slides, private copies, the layouts they are saved on. */
	finish: (tell: (left: LayoutLeftOut) => void) => Promise<void>;
}

export function layoutsForSave(
	deck: DeckParts,
	rooms: readonly RoomParts[],
	slides: readonly PptxSlide[],
	source: ElementCopySource | undefined,
	addLayout: AddLayout,
): LayoutsForSave {
	const own = source && ownLayoutsOf(source);
	/** Parts that came into the file after `source` was taken, and layouts that cannot come. */
	const added = new Set<string>();
	const refused = new Set<string>();
	const taker: LayoutTaker = {
		async add(sent) {
			const part = await addLayout(sent);
			if (part === undefined) refused.add(sent.layout);
			else added.add(part);
			return part;
		},
		isAdded: (part) => added.has(part),
		isBusy: (id) => refused.has(id),
	};
	/** The layout of a slide that has none of this file, in the room it is from. */
	const placeOf = ({ layoutPath }: PptxSlide) => {
		const name = readRoomLayoutName(layoutPath);
		if (!name) return undefined;
		const layouts = deck.layouts.get(name.tag);
		const isLive = rooms.some((room) => room.layouts === layouts && room.session);
		return { path: name.path, layouts, isLive, part: layouts?.local.get(name.path) };
	};
	const isNamed = async ({ layoutName }: PptxSlide, path: string): Promise<boolean> =>
		(await own!.nameOf(path)) === plainLayoutName(layoutName);
	/**
	 * Whether the file the slide is from is this one, as far as its pictures tell: two files without
	 * any look the same.
	 */
	const isSameFile = async (slide: PptxSlide, path: string): Promise<boolean> =>
		source?.fingerprint !== undefined &&
		slide.packageFingerprint === source.fingerprint &&
		Object.keys(source.files).some((part) => /^ppt\/media\/.+\.(?:png|jpe?g|gif)$/iu.test(part)) &&
		(await isNamed(slide, path));
	/**
	 * Whether what this file has under `path` is what `entry` tells of, before or after an edit: then
	 * this is the file of the session, as far as its names and age tell.
	 */
	const isLike = async (path: string, entry: LayoutEntry | undefined): Promise<boolean> =>
		entry !== undefined &&
		(entry.made === undefined || entry.made === (await own!.made())) &&
		(entry.name === undefined || entry.name === (await own!.nameOf(path)));
	return {
		async look() {
			if (!own) return;
			for (const room of rooms) {
				if (room.session) readLayoutEntries(room);
				await resolveLayouts(room, own, taker);
			}
		},
		isWaiting: () =>
			slides.some((slide) => {
				const { path, layouts, isLive, part } = placeOf(slide) ?? {};
				if (!isLive || !layouts || part !== undefined) return false;
				// Whoever gave it the layout describes that a moment later, unless their release cannot.
				return layouts.described.has(path!)
					? !layouts.missing.has(path!)
					: Date.now() - (layouts.seen.get(path!) ?? 0) < DESCRIBED_MS;
			}),
		async finish(tell) {
			if (!source) return;
			const names = new Map<string, Promise<string>>();
			for (const [index, slide] of slides.entries()) {
				const place = placeOf(slide);
				if (place?.part !== undefined) {
					slide.layoutPath = place.part;
					continue;
				}
				if (slide.layoutPath !== undefined && added.has(slide.layoutPath)) continue;
				if (place) {
					const { path, layouts } = place;
					const entry = layouts?.described.get(path);
					const isTold = !layouts || entry !== undefined;
					const isPath = LAYOUT_PART.test(path);
					const isHere = isPath && Object.hasOwn(source.files, path);
					// As with a client of an earlier release: what is under that path here can be right.
					const isOwn =
						isHere && (!isTold || (await isLike(path, entry)) || (await isNamed(slide, path)));
					slide.layoutPath = isOwn ? path : NOWHERE;
					if (isTold || !isHere || !(await isSameFile(slide, path)))
						tell({
							slide,
							index,
							tooLarge: layouts?.missing.get(path) === true,
							// Anybody can write a wrong description, at any time: that alone keeps nobody's work
							// out of the file.
							isElsewhere: !isHere && isPath && isTold && !isNewLayoutName(path),
						});
				}
				slide.layoutPath = (await layoutInFile(slide, source.files, names)) ?? slide.layoutPath;
			}
		},
	};
}
