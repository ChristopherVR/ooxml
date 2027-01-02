/**
 * collaboration-layouts-save.ts: the layouts of the slides of a shared deck that is being saved.
 *
 * Each slide goes on its own layout, which is put into the file first when it lacks that. Only one
 * that nobody could send is replaced, by the layout of this file with the same name.
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import type { ElementCopySource } from '../../core/carried/copy-source';
import { layoutInFile } from '../../core/carried/shared-layout';
import type { AddLayout } from '../../core/utils/shared-model';
import {
	type LayoutTaker,
	readLayoutEntries,
	resolveLayouts,
} from './collaboration-layouts-session';
import { OwnLayouts } from './collaboration-own-layouts';
import type { RoomParts } from './collaboration-parts';

/** In no file, so that the name decides. */
const NOWHERE = 'ppt/slideLayouts/-.xml';

const DESCRIBED_MS = 1500;

export interface LayoutsForSave {
	/** Take in what the rooms have by now. */
	look: () => Promise<void>;
	/** Whether a layout can still come. */
	isWaiting: () => boolean;
	/** Give the slides, private copies, the layouts they are saved on. */
	finish: (tell: (slide: PptxSlide, index: number, tooLarge: boolean) => void) => Promise<void>;
}

export function layoutsForSave(
	rooms: readonly RoomParts[],
	slides: readonly PptxSlide[],
	source: ElementCopySource | undefined,
	addLayout: AddLayout,
): LayoutsForSave {
	const own = source && new OwnLayouts(source);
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
	/** The room a slide is from, and the path of its layout there. */
	const placeOf = ({ id, layoutPath }: PptxSlide) => {
		for (const { layouts, session } of rooms) {
			const shown = layouts.shown.get(id);
			if (shown && (layoutPath === shown.local || layoutPath === shown.before))
				return { layouts, path: shown.room, isLive: session !== undefined };
		}
		return undefined;
	};
	const unresolved = (slide: PptxSlide) => {
		const place = placeOf(slide);
		const isOpen = place?.layouts.described.has(place.path) && !place.layouts.local.has(place.path);
		return isOpen ? place : undefined;
	};
	return {
		async look() {
			if (!own) return;
			for (const room of rooms) {
				if (room.session) readLayoutEntries(room);
				if (await resolveLayouts(room, own, taker)) room.media.readAgain();
			}
		},
		isWaiting: () =>
			slides.some((slide) => {
				const place = placeOf(slide);
				if (!place?.isLive) return false;
				const { layouts, path } = place;
				// Whoever gave it the layout describes that a moment later, unless their release cannot.
				if (!layouts.described.has(path) && !layouts.brought.has(path))
					return Date.now() - (layouts.seen.get(path) ?? 0) < DESCRIBED_MS;
				return unresolved(slide) !== undefined && !layouts.missing.has(path);
			}),
		async finish(tell) {
			if (!source) return;
			const names = new Map<string, Promise<string>>();
			for (const [index, slide] of slides.entries()) {
				const place = placeOf(slide);
				const local = place?.layouts.local.get(place.path);
				if (local !== undefined) slide.layoutPath = local;
				if (slide.layoutPath !== undefined && added.has(slide.layoutPath)) continue;
				const open = unresolved(slide);
				if (open) slide.layoutPath = NOWHERE;
				slide.layoutPath = (await layoutInFile(slide, source.files, names)) ?? slide.layoutPath;
				if (open) tell(slide, index, open.layouts.missing.get(open.path) === true);
			}
		},
	};
}
