import { DocxEditorApi } from './element-api';
import { runWordAction, wordHistoryState } from './building-blocks';
import {
	goToWordPage,
	setWordZoom,
	stepWordZoom,
	wordPageStatus,
	wordZoom,
} from './building-blocks-status';
import { isDocumentView, type DocumentView } from './document-views';
import type { DocxEditorMode } from './events';

/**
 * The lifecycle surface of `<docx-editor>` that every framework handle exposes: pages, zoom,
 * history, the editing mode and the document view. Each member reads the live editor, so the
 * values are current whenever they are called; the matching events (`page-change`,
 * `zoom-change`, `mode-change`, `dirty-change`) say when to read them again.
 */
export abstract class DocxEditorLifecycle extends DocxEditorApi {
	/** The page shown in Print Layout (from 1); 1 in the views without pages. */
	getPage(): number {
		return wordPageStatus(this.core)?.current ?? 1;
	}

	/** The number of pages Print Layout shows (approximate pagination); 1 without pages. */
	getPageCount(): number {
		return wordPageStatus(this.core)?.total ?? 1;
	}

	/** Scrolls Print Layout to `page` (from 1, clamped to the pages); false in a view without pages. */
	goToPage(page: number): boolean {
		return goToWordPage(this.core, page);
	}

	/** The next page in Print Layout; false on the last page or without pages. */
	nextPage(): boolean {
		const status = wordPageStatus(this.core);
		return Boolean(status && status.current < status.total) && this.goToPage(this.getPage() + 1);
	}

	/** The previous page in Print Layout; false on the first page or without pages. */
	previousPage(): boolean {
		const status = wordPageStatus(this.core);
		return Boolean(status && status.current > 1) && this.goToPage(this.getPage() - 1);
	}

	/** The zoom in percent (100 is actual size). */
	getZoom(): number {
		return wordZoom(this.core);
	}

	/**
	 * Zooms to `percent`, clamped to the status bar's range (25 to 200), as a zoom the
	 * reader chose: the automatic fit to a narrow window stops. False for a value that is not a number.
	 */
	setZoom(percent: number): boolean {
		return setWordZoom(this.core, percent);
	}

	/** One zoom step (10 percentage points) in. */
	zoomIn(): boolean {
		return stepWordZoom(this.core, 1);
	}

	/** One zoom step (10 percentage points) out. */
	zoomOut(): boolean {
		return stepWordZoom(this.core, -1);
	}

	/** Whether Undo would change the story being edited (false while read-only or loading). */
	canUndo(): boolean {
		return wordHistoryState(this.core).canUndo;
	}

	/** Whether Redo would change the story being edited (false while read-only or loading). */
	canRedo(): boolean {
		return wordHistoryState(this.core).canRedo;
	}

	/** Undoes the last edit, as Ctrl+Z does; false when nothing could be undone. */
	undo(): boolean {
		return this.canUndo() && runWordAction(this.core, { type: 'history', key: 'undo' });
	}

	/** Redoes the last undone edit, as Ctrl+Y does; false when nothing could be redone. */
	redo(): boolean {
		return this.canRedo() && runWordAction(this.core, { type: 'history', key: 'redo' });
	}

	/** `view` while the editor is read-only for any reason (the host's switch, a role, a lock), else `edit`. */
	getMode(): DocxEditorMode {
		return this.core.readOnly ? 'view' : 'edit';
	}

	/**
	 * Sets the host's read-only switch, as the Editing / Viewing button does, and reports
	 * `readonly-change`. `edit` cannot lift a `viewer` role or another lock: `getMode()` then stays
	 * `view`.
	 */
	setMode(mode: DocxEditorMode): void {
		const { core } = this;
		const readOnly = mode === 'view';
		if (core.hostReadOnly === readOnly) return;
		core.reportReadOnly(() => (core.readOnly = readOnly));
	}

	/** The document view shown: `print` (Print Layout), `draft`, `web`, `read`, `outline` or `focus`. */
	getView(): DocumentView {
		return this.core.pages.views.active;
	}

	/** Switches the document view, as View > Views does; false for an unknown view. */
	setView(view: DocumentView): boolean {
		if (!isDocumentView(view)) return false;
		this.core.pages.setViewMode(view);
		return true;
	}
}
