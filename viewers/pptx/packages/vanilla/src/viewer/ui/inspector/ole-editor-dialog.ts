import { buildOleEditDialogDescriptor, createOleContentController } from 'ooxml-ui/pptx';
import type { OlePptxElement } from 'pptx-viewer-core';

import type { Translator } from '../../i18n';
import { createEl } from '../../render';
import { appendDialogActions } from '../dialog-footer';
import { createParityDialogShell } from '../parity-dialog-shell';
import type { RegionSet } from '../region-set';
import {
	renderOleDeckEditor,
	renderOleDocumentEditor,
	renderOleSheetGrid,
} from './ole-editor-dialog-tabs';

/** Sink for a committed OLE content edit, matching `InspectorHandlers.setOleContent`. */
export interface OleEditorDialogDeps {
	onUpdateElement(patch: Partial<OlePptxElement>): void;
	/** The viewer's dialog regions: the dialog closes with the viewer. */
	regions?: RegionSet;
}

/**
 * "Edit content" dialog for an embedded OLE object: a spreadsheet grid,
 * document paragraph list, or nested-deck slide title list depending on the
 * payload kind (`buildOleEditDialogDescriptor`), plus a Replace File action
 * always available regardless of kind. Vanilla counterpart of React's
 * `OleEditorDialog.tsx`, built directly on this binding's DOM idioms rather
 * than a component tree.
 *
 * The shared `createOleContentController` loads the codecs when the dialog
 * opens and writes each edit back, through `deps.onUpdateElement`
 * (`InspectorHandlers.setOleContent`), the same patch mechanism every other
 * inspector field already uses, so undo/history/collaboration sync works
 * exactly like a typed-field edit.
 */
export function openOleEditorDialog(
	doc: Document,
	t: Translator,
	element: OlePptxElement,
	deps: OleEditorDialogDeps,
): void {
	const descriptor = buildOleEditDialogDescriptor(element);
	const shell = createParityDialogShell(
		doc,
		t,
		t(descriptor.titleKey),
		deps.regions && { regions: deps.regions },
	);
	shell.dialog.classList.add('pptxv-ole-edit-dialog');

	const loading = createEl(doc, 'p', 'pptxv-ole-edit-loading');
	loading.textContent = t('pptx.ole.editDialog.loading');
	const error = createEl(doc, 'p', 'pptxv-ole-edit-error');
	error.setAttribute('role', 'alert');
	const content = createEl(doc, 'div', 'pptxv-ole-edit-content');
	shell.body.append(loading, error, content);

	const controller = createOleContentController();
	let revision: number | undefined;
	const render = (): void => {
		const state = controller.getSnapshot();
		loading.hidden = !state.loading;
		error.hidden = !state.errorKey;
		error.textContent = state.errorKey ? t(state.errorKey) : '';
		const shown = state.content;
		if (!shown || shown.revision === revision) {
			return;
		}
		revision = shown.revision;
		content.replaceChildren(
			shown.kind === 'sheet'
				? renderOleSheetGrid(doc, t, shown.grid, controller.editCell)
				: shown.kind === 'document'
					? renderOleDocumentEditor(doc, t, shown.paragraphs, controller.editParagraph)
					: renderOleDeckEditor(doc, t, shown.slides, controller.editSlideText),
		);
	};
	controller.subscribe(render);
	controller.open(element, (patch) => deps.onUpdateElement(patch));
	render();
	if (!descriptor.contentTab) {
		const message = createEl(doc, 'p', 'pptxv-ole-edit-empty');
		message.textContent = t('pptx.ole.editDialog.unsupported');
		content.replaceChildren(message);
	}

	const fileInput = doc.createElement('input');
	fileInput.type = 'file';
	fileInput.hidden = true;
	fileInput.addEventListener('change', () => {
		const file = fileInput.files?.[0];
		fileInput.value = '';
		if (!file) {
			return;
		}
		void controller.replaceFile(file).then((replaced) => {
			if (replaced) {
				shell.close();
			}
		});
	});
	shell.footer.appendChild(fileInput);
	appendDialogActions(doc, shell.footer, [
		{
			id: 'replace',
			label: t('pptx.ole.editDialog.replaceFile'),
			align: 'start',
			run: () => fileInput.click(),
		},
		{
			id: 'save',
			label: t('pptx.ole.editDialog.save'),
			variant: 'primary',
			run: () => shell.close(),
		},
	]);
}
