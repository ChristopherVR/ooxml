/**
 * editor-history-theme.ts: a theme change as an undo step over the loader's theme signals
 * (`render/theme-history` in `ooxml-ui/pptx`).
 *
 * Every snapshot records the loader's theme (its colour scheme, font scheme and name, and each
 * slide master's theme part) and colour map; an undo or redo that crosses a theme change puts them
 * back and writes the parts that differ into the handler's theme parts, so a save after it writes
 * the theme the slides show. A step across a theme applied by path points the masters back.
 */
import {
	crossedMasterPackage,
	historyPackage,
	historyTheme,
	loadedThemeName,
	restoreCrossedTheme,
	restoreSlideMasters,
	withHistoryMasterThemes,
} from 'ooxml-ui/pptx';
import type { HistoryTheme, MasterPackage } from 'ooxml-ui/pptx';
import type { PptxHandoutMaster, PptxNotesMaster, PptxSlideMaster } from 'pptx-viewer-core';

import type { LoadContentService } from './load-content.service';

/** What an undo snapshot keeps of the loader: the theme, and the masters, which are not slides. */
export interface RecordedTheme {
	theme?: HistoryTheme;
	themeColorMap?: Record<string, string>;
	/** Whole values: an edit of the Notes or Handout Master replaces one, so no copy is needed. */
	notesMaster?: PptxNotesMaster;
	handoutMaster?: PptxHandoutMaster;
	/** For the shapes and backgrounds of Slide Master view. */
	slideMasters?: PptxSlideMaster[];
	/** The package those masters are in: a Slide Master view command replaces it. */
	masterPackage?: MasterPackage;
}

/** What an undo step records of the loader's theme. */
export function recordLoaderTheme(loader: LoadContentService | null): RecordedTheme {
	const theme = historyTheme(loader?.theme(), loader?.slideMasters());
	const themeColorMap = loader?.themeColorMap();
	const notesMaster = loader?.notesMaster();
	const handoutMaster = loader?.handoutMaster();
	const slideMasters = loader?.slideMasters();
	const masterPackage = historyPackage(
		loader?.getHandler?.(),
		loader?.parsedData?.()?.layoutOptions,
	);
	return {
		...(masterPackage ? { masterPackage } : {}),
		...(theme ? { theme } : {}),
		...(notesMaster ? { notesMaster } : {}),
		...(handoutMaster ? { handoutMaster } : {}),
		...(slideMasters ? { slideMasters } : {}),
		...(themeColorMap ? { themeColorMap: { ...themeColorMap } } : {}),
	};
}

/** An undo or redo moved from `current` to `target`: put a crossed theme change back. */
export function restoreLoaderTheme(
	loader: LoadContentService | null,
	current: RecordedTheme,
	target: RecordedTheme,
): void {
	if (!loader) {
		return;
	}
	// A step from before the view gave the deck its default master keeps that master.
	loader.notesMaster.set(target.notesMaster ?? loader.notesMaster());
	loader.handoutMaster.set(target.handoutMaster ?? loader.handoutMaster());
	// Across a Slide Master view command: its package comes back, before the theme.
	const crossed = crossedMasterPackage(current, target);
	if (crossed) {
		loader.restoreMasterPackage(crossed.handler, crossed.slideMasters, crossed.layoutOptions);
	} else {
		const edited = loader.slideMasters();
		const undone = restoreSlideMasters(edited, target.slideMasters);
		if (undone !== edited) {
			loader.slideMasters.set(undone);
		}
	}
	const theme = restoreCrossedTheme(
		loader.theme(),
		current.theme,
		target.theme,
		loader.getHandler(),
		loadedThemeName(loader.themeOptions(), loader.slideMasters()),
	);
	if (theme) {
		loader.theme.set(theme);
		loader.themeColorMap.set(target.themeColorMap ? { ...target.themeColorMap } : undefined);
		const masters = loader.slideMasters();
		const restored = withHistoryMasterThemes(masters, target.theme);
		if (restored !== masters) {
			loader.slideMasters.set([...restored]);
		}
	}
}
