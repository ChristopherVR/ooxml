/**
 * ole-editor-dialog.component.ts: "Edit content" dialog for an embedded OLE
 * object.
 *
 * Selector: `pptx-ole-editor-dialog`
 *
 * Angular port of the React `OleEditorDialog`. Presents a spreadsheet grid,
 * document paragraph list, or nested-deck slide title list depending on the
 * payload kind (`buildOleEditDialogDescriptor`), plus a Replace File action
 * always available regardless of kind. Composes {@link ModalDialogComponent}
 * for the shell and the three per-kind tab editors
 * ({@link OleSheetGridEditorComponent}, {@link OleDocumentEditorComponent},
 * {@link OleDeckEditorComponent}).
 *
 * The shared `createOleContentController` loads the codecs when the dialog
 * opens and writes each edit back, through the same `patch` output every other
 * inspector field already uses (via `ElementMiscPropertiesComponent`), so
 * undo/history/collaboration sync works exactly like a typed-field edit.
 *
 * Behaviour:
 *  - The host owns the `open` flag; loading happens reactively (an `effect`)
 *    whenever the dialog opens or the element changes, for whichever content
 *    tab the descriptor selects. A browser cannot run the native application
 *    that owns the object, so the descriptor's tab kind never changes while
 *    the dialog is open.
 *  - Each per-kind editor reports every blur; the controller sees whether
 *    anything changed, and shows the content again only when the file does not
 *    hold what the fields show.
 *  - Replace File always closes the dialog on success (the tab kind may no
 *    longer apply to the new payload, so there is nothing to keep showing).
 */
import {
	ChangeDetectionStrategy,
	Component,
	DestroyRef,
	ElementRef,
	computed,
	effect,
	inject,
	input,
	output,
	untracked,
	viewChild,
} from '@angular/core';
import { TranslatePipe } from '@ngx-translate/core';
import { buildOleEditDialogDescriptor, createOleContentController } from 'ooxml-ui/pptx';
import type { OlePptxElement, PptxElement } from 'pptx-viewer-core';

import { controllerSignal } from './controller-signal';
import type { DialogFooterActionSpec } from './dialog-footer.component';
import { DialogFooterComponent } from './dialog-footer.component';
import { ModalDialogComponent } from './modal-dialog.component';
import { OleDeckEditorComponent } from './ole-deck-editor.component';
import type { OleDeckElementEdit } from './ole-deck-editor.component';
import type { OleParagraphEdit } from './ole-document-editor.component';
import { OleDocumentEditorComponent } from './ole-document-editor.component';
import type { OleSheetCellEdit } from './ole-sheet-grid-editor.component';
import { OleSheetGridEditorComponent } from './ole-sheet-grid-editor.component';

@Component({
	selector: 'pptx-ole-editor-dialog',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	imports: [
		DialogFooterComponent,
		ModalDialogComponent,
		OleSheetGridEditorComponent,
		OleDocumentEditorComponent,
		OleDeckEditorComponent,
		TranslatePipe,
	],
	template: `
		<pptx-modal-dialog
			[open]="open()"
			[title]="descriptor().titleKey | translate"
			(close)="requestClose()"
		>
			<div class="pptx-ole-edit-body">
				@if (descriptor().contentTab && state().loading) {
					<p class="pptx-ole-edit-status">{{ 'pptx.ole.editDialog.loading' | translate }}</p>
				}
				@if (state().errorKey; as errorKey) {
					<p class="pptx-ole-edit-error" role="alert">{{ errorKey | translate }}</p>
				}
				@for (content of shown(); track content.revision) {
					@switch (content.kind) {
						@case ('sheet') {
							<pptx-ole-sheet-grid-editor [grid]="content.grid" (cellEdit)="onCellEdit($event)" />
						}
						@case ('document') {
							<pptx-ole-document-editor
								[paragraphs]="content.paragraphs"
								(paragraphEdit)="onParagraphEdit($event)"
							/>
						}
						@case ('deck') {
							<pptx-ole-deck-editor
								[slides]="content.slides"
								(deckElementEdit)="onDeckElementEdit($event)"
							/>
						}
					}
				}
				@if (!descriptor().contentTab) {
					<p class="pptx-ole-edit-status">
						{{ 'pptx.ole.editDialog.unsupported' | translate }}
					</p>
				}
			</div>

			<div footer class="pptx-ole-edit-footer">
				<input
					#fileInput
					type="file"
					class="pptx-ole-edit-file-input"
					(change)="onFileChosen($event)"
				/>
				<pptx-dialog-footer [actions]="footerActions()" (action)="onFooterAction($event)" />
			</div>
		</pptx-modal-dialog>
	`,
	styleUrl: './ole-editor-dialog.component.css',
})
export class OleEditorDialogComponent {
	/** Footer actions for the shared `pptx-ui-dialog-footer`. */
	protected readonly footerActions = computed<DialogFooterActionSpec[]>(() => [
		{ id: 'replace', labelKey: 'pptx.ole.editDialog.replaceFile', align: 'start' as const },
		{ id: 'save', labelKey: 'pptx.ole.editDialog.save', variant: 'primary' as const },
	]);

	protected onFooterAction(id: string): void {
		if (id === 'replace') {
			this.triggerFileInput();
		} else {
			this.requestClose();
		}
	}

	/** Whether the dialog is visible. */
	readonly open = input<boolean>(false);

	/** The OLE element being edited. */
	readonly element = input.required<OlePptxElement>();

	/** Fired with the field patch to commit whenever an edit changes the payload. */
	readonly patch = output<Partial<PptxElement>>();

	/** Fired when the dialog is dismissed (backdrop, `x`, Escape, Save, or a successful Replace File). */
	readonly close = output<void>();

	private readonly fileInput = viewChild<ElementRef<HTMLInputElement>>('fileInput');

	/** Which tab/kind this element's payload maps to, and the dialog furniture. */
	protected readonly descriptor = computed(() => buildOleEditDialogDescriptor(this.element()));

	private readonly controller = createOleContentController();
	protected readonly state = controllerSignal(this.controller);
	/** The content as a list of one, so that `track` builds the fields again with its revision. */
	protected readonly shown = computed(() => {
		const { content } = this.state();
		return content ? [content] : [];
	});

	constructor() {
		inject(DestroyRef).onDestroy(() => this.controller.close());

		effect(() => {
			if (!this.open()) {
				untracked(() => this.controller.close());
				return;
			}
			const element = this.element();
			untracked(() =>
				this.controller.open(element, (patch) => this.patch.emit(patch as Partial<PptxElement>)),
			);
		});
	}

	protected onCellEdit({ row, col, value }: OleSheetCellEdit): Promise<void> {
		return this.controller.editCell(row, col, value);
	}

	protected onParagraphEdit({ index, text }: OleParagraphEdit): Promise<void> {
		return this.controller.editParagraph(index, text);
	}

	protected onDeckElementEdit({ slideIndex, elementId, text }: OleDeckElementEdit): Promise<void> {
		return this.controller.editSlideText(slideIndex, elementId, text);
	}

	protected onFileChosen(event: Event): void {
		const input = event.target as HTMLInputElement;
		const file = input.files?.[0];
		// The same file can be chosen again after a failure.
		input.value = '';
		if (file) {
			void this.replaceFile(file);
		}
	}

	private async replaceFile(file: File): Promise<void> {
		if (await this.controller.replaceFile(file)) {
			this.close.emit();
		}
	}

	protected triggerFileInput(): void {
		this.fileInput()?.nativeElement.click();
	}

	protected requestClose(): void {
		this.close.emit();
	}
}
