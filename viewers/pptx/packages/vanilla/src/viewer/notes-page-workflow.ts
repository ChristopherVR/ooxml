import type {
	NotesPageChangeEvent,
	NotesPageObjectsEvent,
	NotesPageSelectEvent,
	ResolvedCustomization,
} from 'ooxml-ui/pptx';
import { isDialogAvailable } from 'ooxml-ui/pptx';

import type { EditorController } from './editor';
import type { Translator } from './i18n';
import type { Store, ViewerState } from './state';

export interface NotesPageWorkflowHost {
	doc: Document;
	t: Translator;
	store: Store<ViewerState>;
	editor: EditorController;
	root(): HTMLElement;
	goToSlide(index: number): void;
	getLinkedContentAllowed?(): boolean;
	getCustomization?(): ResolvedCustomization;
}

/**
 * View > Notes Page: mounts the shared `pptx-ui-notes-page`, keeps it on the store's deck and
 * slide while it is open, and releases both on close or viewer teardown.
 */
export function createNotesPageWorkflow(host: NotesPageWorkflowHost): {
	open(): void;
	close(): void;
} {
	let release: (() => void) | null = null;
	const close = (): void => {
		release?.();
		release = null;
	};
	return {
		open() {
			close();
			const view = host.doc.createElement('pptx-ui-notes-page');
			const sync = (state: ViewerState): void => {
				view.state = {
					slides: state.slides,
					slideIndex: state.currentSlide,
					deckLoad: state.deckLoad,
					canvasSize: state.canvasSize,
					notesSize: state.notesCanvasSize,
					notesMaster: state.notesMaster,
					templateElementsBySlideId: state.templateElementsBySlideId,
					mediaDataUrls: state.mediaDataUrls,
					theme: state,
					tableStyleMap: state.tableStyleMap,
					fieldSources: state,
					linkedContent: host.getLinkedContentAllowed?.() === true,
					canEdit: state.editable,
					hasEquationDialog:
						!host.getCustomization || isDialogAvailable(host.getCustomization(), 'equation'),
					translate: host.t,
				};
			};
			view.addEventListener('notes-page-change', (event) => {
				const { notes, segments, slideIndex } = (event as NotesPageChangeEvent).detail;
				host.editor.commitNotes(notes, segments, slideIndex);
			});
			view.addEventListener('notes-page-objects', (event) => {
				const { slideIndex, notesShapes } = (event as NotesPageObjectsEvent).detail;
				host.editor.commitNotesShapes(slideIndex, notesShapes);
			});
			view.addEventListener('notes-page-select', (event) =>
				host.goToSlide((event as NotesPageSelectEvent).detail.slideIndex),
			);
			view.addEventListener('notes-page-close', close);
			sync(host.store.get());
			const unsubscribe = host.store.subscribe(sync);
			host.root().append(view);
			release = () => {
				unsubscribe();
				view.remove();
			};
		},
		close,
	};
}
