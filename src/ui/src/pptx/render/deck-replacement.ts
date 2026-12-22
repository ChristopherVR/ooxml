import { backstagePresentationBytes } from './backstage';
import type { SaveProgressController } from './controller/save-progress-controller';
import { confirmDiscardChangesDialog, type ViewerDialogContext } from './viewer-dialogs';

/**
 * File > New, Open, Recent and the cloud places put another presentation in this one's place. This
 * is the one decision behind them for every binding: ask first when work could be lost, never let
 * a slow New land on a presentation that was opened after it, and report what failed.
 *
 * A host that sets new bytes or calls the viewer's API does not come through here, so it is never
 * asked. Neither is one that handles File > Open itself (`onOpenFile`): what becomes of the open
 * presentation is its decision, and so is the question (the suite opens another tab).
 */
export interface DeckReplacementOptions {
	/** Whether the open presentation has edits that no save has taken. */
	isDirty: () => boolean;
	/** The saves of the open presentation: one that runs or failed may still lose work. */
	saves: Pick<SaveProgressController, 'unsettled' | 'documentChanged'>;
	/** The translator and the element the question mounts at, read when it is asked. */
	dialog: () => ViewerDialogContext;
	/** Reading or creating the other presentation failed. */
	onError: (message: string, error: unknown) => void;
}

export interface OpenReplacement<T> {
	/** Gives the presentation: the picker, the recent file. Nothing to open is null. */
	read: () => T | null | undefined | Promise<T | null | undefined>;
	/** Loads what was read. */
	load: (file: T) => unknown;
}

export interface NewReplacement {
	templateId: string;
	/** Whether the open deck has no whole package yet, so New must open like a file. */
	opensAsFile: () => boolean;
	/** Whether Undo brings the old slides back after {@link swap}; then nothing is lost. */
	undoable: boolean;
	/** Swaps the slides of the open deck. */
	swap: () => void;
	/** Loads the new presentation like a file. */
	load: (bytes: Uint8Array) => unknown;
}

export interface DeckReplacement {
	/** File > Open and Recent. Asks before `read`, so no picker opens after a "no". */
	open: <T>(request: OpenReplacement<T>) => Promise<void>;
	/** File > New. */
	create: (request: NewReplacement) => Promise<void>;
	/** Every load calls this as it starts, whoever asked for it. */
	loadStarted: () => void;
}

export function createDeckReplacement(options: DeckReplacementOptions): DeckReplacement {
	let loads = 0;
	let asking = false;

	/** Whether the request may go on. Without a question this answers in the same task. */
	const mayReplace = (kind: 'new' | 'open'): true | Promise<boolean> => {
		if (!options.isDirty() && !options.saves.unsettled()) {
			return true;
		}
		// A second command while the question is up is not a second question.
		if (asking) {
			return Promise.resolve(false);
		}
		asking = true;
		const before = loads;
		return confirmDiscardChangesDialog(kind, options.dialog())
			.then((agreed) => agreed && loads === before)
			.finally(() => {
				asking = false;
			});
	};

	const run = async (work: () => Promise<void>): Promise<void> => {
		try {
			await work();
		} catch (error) {
			options.onError(options.dialog().t('pptx.viewer.loadError'), error);
		}
	};

	return {
		loadStarted() {
			loads += 1;
			options.saves.documentChanged();
		},
		open: ({ read, load }) =>
			run(async () => {
				const answer = mayReplace('open');
				if (answer !== true && !(await answer)) {
					return;
				}
				const before = loads;
				const found = read();
				// A file at hand loads in the same task.
				const file = found instanceof Promise ? await found : found;
				if (file && loads === before) {
					loads += 1;
					await load(file);
				}
			}),
		create: ({ templateId, opensAsFile, undoable, swap, load }) =>
			run(async () => {
				if (opensAsFile() || !undoable) {
					const answer = mayReplace('new');
					if (answer !== true && !(await answer)) {
						return;
					}
				}
				// Read again: the deck may have become whole while the question was up.
				if (!opensAsFile()) {
					swap();
					return;
				}
				const before = loads;
				const bytes = await backstagePresentationBytes(templateId);
				if (loads === before) {
					loads += 1;
					await load(bytes);
				}
			}),
	};
}
