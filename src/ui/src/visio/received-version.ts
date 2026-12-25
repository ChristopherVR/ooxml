// A version of the open drawing with the changes of others, as `controller.showVersion` takes it:
// what of the view goes on in it. Only live changes load this.
import type { VisioDocument } from 'ooxml-core/visio';
import type { DrawingChanges, LinkedMerger } from 'ooxml-core/visio/collab';
import type { DocumentHistory, snapshotSelection } from 'ooxml-core/visio/ui';
import type { ShownOf, ViewerState } from './controller';
import { followOverrides, followPage, followSelection, followShape } from './received-view';
import type { CancellableParser } from './worker-parser';

/** Where a page, or a shape on it, is in the version; undefined when it is gone. */
export type PlaceInVersion = (place: {
	pageId: string;
	shapeId?: string;
}) => { pageId: string; shapeId?: string } | undefined;

type ShownState = Pick<
	ViewerState,
	'document' | 'pageIndex' | 'layerVisibilityOverrides' | 'search' | 'selectedShapes'
>;
export interface ReceivedVersion {
	readonly bytes: Uint8Array;
	/** Asked in the task that shows it. */
	readonly mayShow: () => boolean;
	/**
	 * Reads it and tells what is shown of it in place of a state of the open drawing. What the
	 * editor has loaded is handed over: an import would make a file of its own of it.
	 */
	read(
		parse: (
			pages: readonly string[] | undefined,
			parser: CancellableParser,
		) => Promise<VisioDocument>,
	): Promise<
		(
			open: ViewerState,
			shownOf: ShownOf,
			select: typeof snapshotSelection,
		) => Omit<ReturnType<ShownOf>, 'search'> & {
			next: ShownState & { document: VisioDocument };
		}
	>;
	record(history: DocumentHistory): void;
	readonly where: PlaceInVersion | undefined;
}

export function receivedVersion(options: {
	bytes: Uint8Array;
	/** It has edits of the user that are not stored. */
	isUnsaved: boolean;
	/** How it differs from the open drawing. Without it, pages and shapes count as the same by id. */
	changes: DrawingChanges | undefined;
	/** The undo steps cannot go on from it, so they are dropped. */
	isNewHistory: boolean;
	join: LinkedMerger['join'];
	/** Reads it: not the parser of the drawing, whose reads cancel each other. */
	parser: CancellableParser;
	mayShow(): boolean;
}): ReceivedVersion {
	const { bytes, isUnsaved, changes, isNewHistory, parser } = options;
	const link = changes?.link;
	return {
		bytes,
		mayShow: () => options.mayShow(),
		record(history) {
			if (isNewHistory) history.restart(bytes, isUnsaved);
			else history.receive(bytes, link, isUnsaved, options.join);
		},
		where:
			link &&
			(({ pageId, shapeId }) => {
				if (shapeId !== undefined) return followShape(link, pageId, shapeId);
				const now = followPage(link, pageId);
				return now === undefined ? undefined : { pageId: now };
			}),
		async read(parse) {
			const document = await parse(isNewHistory ? undefined : changes?.pages, parser);
			return (open, shownOf, select) => {
				const oldPageId = open.document?.pages[open.pageIndex]?.id;
				const pageId = oldPageId === undefined ? undefined : followPage(link, oldPageId);
				const found = document.pages.findIndex((page) => page.id === pageId);
				const pageIndex =
					found >= 0 ? found : Math.min(open.pageIndex, Math.max(0, document.pages.length - 1));
				const layerVisibilityOverrides = followOverrides(
					link,
					open.document,
					document,
					open.layerVisibilityOverrides,
				);
				const { visible, searchIndex, search } = shownOf(
					document,
					layerVisibilityOverrides,
					open.search.query,
				);
				const selectedShapes =
					found < 0
						? []
						: select(
								document,
								pageIndex,
								followSelection(link, oldPageId, open.selectedShapes),
								visible,
							);
				const next = { document, pageIndex, layerVisibilityOverrides, search, selectedShapes };
				return { visible, searchIndex, next };
			};
		},
	};
}
