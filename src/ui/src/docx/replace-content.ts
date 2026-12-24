/** `<docx-editor>.replaceContent`: new bytes shown as a change of the open document. */
import { TextSelection } from 'prosemirror-state';
import type { LoadedDocument } from 'ooxml-core/docx';
import { assertReplaceable } from '../files/content-replacement';
import type { EditorCore } from './editor-core';
import { keepProtection } from './protected-copies';

/** Handed to the element's load path, which keeps what belongs to the file while one is set. */
export interface ContentReplacement {
	/** Runs once the new document is read, in the task that shows it. Throws to leave it unshown. */
	begin(session: LoadedDocument): void;
}

/** The open document as it was when the new content was handed over. */
type Opened = Pick<EditorCore, 'revision' | 'loadGeneration'>;

export async function replaceWordContent(
	core: EditorCore,
	opened: Opened,
	open: (replacement: ContentReplacement) => Promise<void>,
	/** The content is a stored version of the file, and whether edits are left to save. */
	stored?: 'saved' | 'dirty',
): Promise<void> {
	const check = () =>
		assertReplaceable({
			open: core.element.isConnected && !!core.view,
			readOnly: core.readOnly && !stored,
			// A room still being joined would replace the content just as well.
			shared: core.collab.active || core.room.busy || !!core.room.wanted,
			changed: core.revision !== opened.revision,
		});
	check();
	assertReplaceable({ open: core.loadGeneration === opened.loadGeneration });
	if (core.loading) throw new Error('Wait for the document to finish loading.');
	let restoreView: (() => void) | undefined;
	try {
		await open({
			begin(session) {
				check();
				keepOriginal(core, session);
				core.mailings?.stopPreview();
				restoreView = viewState(core);
			},
		});
	} finally {
		// Also after a failure to draw it: the new content is the document from `begin` on.
		if (restoreView) {
			if (stored) core.notifyStored(stored);
			else {
				core.shell.chrome?.setSaveState('dirty');
				core.notifyChange();
			}
			restoreView();
		}
	}
	// Another load took over while this one was read.
	assertReplaceable({ open: !!restoreView });
}

/** What saving must still respect about the file the document came from. */
function keepOriginal(core: EditorCore, session: LoadedDocument): void {
	const { loaded } = core;
	// What could not be read from the file is still missing, so Info still lists it.
	session.model.warnings = [...new Set([...core.model.warnings, ...session.model.warnings])];
	if (loaded) {
		keepProtection(loaded, session);
		if (loaded.requiresConversionCopy) session.requiresConversionCopy = true;
	}
	if (
		core.requiresMacroCopy ||
		core.requiresSignatureCopy ||
		(loaded?.vba?.hasProject && !session.vba?.hasProject)
	)
		core.recovery?.protect();
}

/** Remembers the selection, focus and scroll position; returns what puts them back. */
function viewState(core: EditorCore): () => void {
	const { view } = core;
	const { canvas } = core.shell;
	const { from, to } = view!.state.selection;
	const focused = view!.hasFocus();
	const scroll = canvas && { top: canvas.scrollTop, left: canvas.scrollLeft };
	return () => {
		const next = core.view;
		if (!next) return;
		const { doc, tr } = next.state;
		const at = (position: number) => doc.resolve(Math.min(position, doc.content.size));
		next.dispatch(tr.setSelection(TextSelection.between(at(from), at(to))));
		if (focused) next.focus();
		if (canvas && scroll) {
			canvas.scrollTop = scroll.top;
			canvas.scrollLeft = scroll.left;
		}
	};
}
