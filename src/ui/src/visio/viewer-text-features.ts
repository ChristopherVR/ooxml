import { canEditDiagram } from './controller';
import type { ProofingProviders } from 'ooxml-core/embedding';
import type { VisioPage, VisioShape } from 'ooxml-core/visio';
import {
	editErrorMessage,
	isEditCancellation,
	loadModule,
	visioFormattingShape,
	visioSelectionIsOnPage,
	visioTextDialogPatch,
	visioTextLanguages,
	visioTextShape,
	type VisioTextDialogPatch,
	type VisioTextDialogValues,
} from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller';
import { TextDialogTargets } from './text-dialog-targets';
import type { ViewerInlineText } from './viewer-inline-text';
import type { VisioTextFeature } from './ribbon-action';
import type { RibbonCommand } from './ribbon-parts';
import { visioFontChoices } from './font-choices';
import { fillOptions, languageOptions } from './text-dialog-options';
import type { TextDialogView } from './viewer-text-dialog';
import { ViewerTextBlockTool } from './viewer-text-block';
import { ViewerTextInsert } from './viewer-text-insert';
import { InsertDialog } from './viewer-insert-dialog';

type Edit = (run: () => Promise<void>, success: string) => void;
const EDITOR = '#edit-text';
const NO_THESAURUS = 'No thesaurus dictionary is bundled with this editor.';
const NO_TRANSLATION = 'No translation service is configured.';

/**
 * Text features: the Text dialog (Font and Paragraph launchers), the Text Block tool, Insert
 * Symbol and Field, and Review Spelling and Language. Spelling is the browser's own spell checker
 * in the shape text editor; no dictionary is bundled.
 */
export class ViewerTextFeatures {
	/** Loaded when it is first opened. */
	#dialog: TextDialogView | undefined;
	#language: InsertDialog;
	#insert: ViewerTextInsert;
	readonly textBlock: ViewerTextBlockTool;
	#initial: VisioTextDialogValues | undefined;
	#targets: TextDialogTargets;
	#editor: HTMLTextAreaElement | undefined;
	constructor(
		private readonly root: ShadowRoot,
		private readonly viewport: HTMLElement,
		private readonly controller: ViewerController,
		private readonly announce: (message: string) => void,
		private readonly edit: Edit,
		private readonly reveal: (panel: 'edit', focus: boolean) => void,
		/** The on-shape text editor: while it is open the dialogs format what is selected in it. */
		private readonly text: () => ViewerInlineText | undefined = () => undefined,
		/** The host's proofing services and the display language they get. */
		private readonly proofing: { providers(): ProofingProviders; locale(): string } = {
			providers: () => ({}),
			locale: () => 'en',
		},
	) {
		this.#targets = new TextDialogTargets(controller, text);
		this.#language = new InsertDialog(
			root,
			'language-dialog',
			'Language',
			[{ name: 'language', label: 'Mark selected text as', choices: true }],
			['OK', 'Cancel'],
			(button) => void this.#applyLanguage(button),
		);
		this.#insert = new ViewerTextInsert(root, controller, announce);
		this.textBlock = new ViewerTextBlockTool(viewport, controller, {
			announce,
			edit,
			changed: (active) =>
				root.querySelector('[command="text-block"]')?.setAttribute('pressed', String(active)),
		});
	}
	#state() {
		const state = this.controller.state;
		const page = state.document?.pages[state.pageIndex];
		const editing = canEditDiagram(state) && !state.loading && !state.edit.busy;
		const onPage =
			!!page && state.selectedShapes.every((item) => visioSelectionIsOnPage(item, page.id));
		const candidates =
			page && onPage ? state.selectedShapes.map((item) => visioFormattingShape(page, item.id)) : [];
		const shapes = candidates.filter((shape) => !!shape);
		const formattable = editing && shapes.length > 0 && shapes.length === candidates.length;
		return {
			state,
			page,
			editing,
			shapes,
			formattable,
			single: editing && onPage && state.selectedShapes.length === 1,
		};
	}
	/** The shape text editor, when it holds the caret for the selected shape. */
	#activeEditor(): HTMLTextAreaElement | undefined {
		const editor = this.#editor;
		return editor?.isConnected && !editor.disabled && !editor.hidden ? editor : undefined;
	}
	run(feature: VisioTextFeature): void {
		const { state, page, editing, shapes, formattable, single } = this.#state();
		if (feature === 'text-block') {
			if (editing || this.textBlock.active) this.textBlock.toggle();
			return;
		}
		if (!editing || !page) return;
		if (feature === 'spelling') return this.#spelling(page);
		if (feature === 'thesaurus') {
			const reason = this.#thesaurusReason();
			return reason ? this.announce(reason) : void this.#thesaurus();
		}
		if (feature === 'translate') {
			const reason = this.#translateReason();
			return reason ? this.announce(reason) : void this.#translate();
		}
		if (feature === 'text-dialog' || feature === 'paragraph-dialog' || feature === 'language') {
			if (!formattable) {
				this.announce('Select shapes with local text to format.');
				return;
			}
			// What is selected is read when the dialog is there: it can change while that loads.
			if (feature !== 'language' && !this.#dialog) return void this.#loadDialog(feature);
			try {
				this.#initial = this.#targets.take(page, shapes);
			} catch (error) {
				// What was typed cannot be stored, so its format cannot be either.
				return this.announce(editErrorMessage(error));
			}
			if (feature === 'language') return this.#openLanguage(this.#initial.language);
			const view = this.#dialog!;
			view.error.textContent = '';
			view.write(this.#initial, visioFontChoices(state.document), this.#targets.scope);
			view.select(feature === 'paragraph-dialog' ? 'paragraph' : 'font');
			view.dialog.show();
			return;
		}
		if (!single || !state.selectedShape) {
			this.announce(`Select one shape to insert a ${feature}.`);
			return;
		}
		const editor = this.#activeEditor();
		this.#insert.open(feature, {
			page,
			shapeId: state.selectedShape.id,
			...(editor ? { editor } : {}),
		});
	}
	async #loadDialog(feature: 'text-dialog' | 'paragraph-dialog'): Promise<void> {
		try {
			const { createTextDialog } = await loadModule(() => import('./viewer-text-dialog'));
			// A second click while it loads must not add a second dialog.
			if (this.controller.destroyed || this.#dialog) return;
			this.#dialog = createTextDialog(this.root, (button) => void this.#applyDialog(button));
			if (this.#state().formattable) this.run(feature);
		} catch (error) {
			this.announce(editErrorMessage(error));
		}
	}
	/** The one selected shape's text, or why Thesaurus cannot run. */
	#thesaurusReason(): string {
		if (!this.proofing.providers().thesaurus) return NO_THESAURUS;
		const { editing, single, shape } = this.#thesaurusShape();
		if (!editing) return 'Open a .vsdx file to edit text.';
		if (!single) return 'Select one shape.';
		return shape?.text.plainText.trim() || this.text()?.editing ? '' : 'The shape has no text.';
	}
	#thesaurusShape() {
		const { state, page, editing, single } = this.#state();
		const id = state.selectedShape?.id;
		return { page, editing, single, shape: page && id ? visioTextShape(page, id) : undefined };
	}
	async #thesaurus(): Promise<void> {
		try {
			const { openVisioThesaurus } = await loadModule(() => import('./viewer-thesaurus'));
			// The selection can have changed while the dialog was loading.
			if (this.controller.destroyed || this.#thesaurusReason()) return;
			const { page, shape } = this.#thesaurusShape();
			if (!page || !shape) return;
			openVisioThesaurus({
				root: this.root,
				controller: this.controller,
				providers: this.proofing.providers(),
				locale: this.proofing.locale(),
				shape,
				pageId: page.id,
				text: this.text(),
				edit: this.edit,
			});
		} catch (error) {
			this.announce(editErrorMessage(error));
		}
	}
	/** The one selected shape's text, or why Translate cannot run. */
	#translateReason(): string {
		if (!this.proofing.providers().translation) return NO_TRANSLATION;
		const { editing, single, shape } = this.#thesaurusShape();
		if (!editing) return 'Open a .vsdx file to edit text.';
		if (!single) return 'Select one shape.';
		return shape?.text.plainText.trim() || this.text()?.editing ? '' : 'The shape has no text.';
	}
	async #translate(): Promise<void> {
		try {
			const { openVisioTranslate } = await loadModule(() => import('./viewer-thesaurus'));
			if (this.controller.destroyed || this.#translateReason()) return;
			const { page, shape } = this.#thesaurusShape();
			if (!page || !shape) return;
			openVisioTranslate({
				root: this.root,
				controller: this.controller,
				providers: this.proofing.providers(),
				locale: this.proofing.locale(),
				shape,
				pageId: page.id,
				text: this.text(),
				edit: this.edit,
			});
		} catch (error) {
			this.announce(editErrorMessage(error));
		}
	}
	async #spellingWithProvider(page: VisioPage): Promise<void> {
		try {
			const { openVisioSpelling } = await loadModule(() => import('./viewer-thesaurus'));
			if (this.controller.destroyed || !this.proofing.providers().spelling) return;
			openVisioSpelling({
				root: this.root,
				controller: this.controller,
				providers: this.proofing.providers(),
				locale: this.proofing.locale(),
				pageId: page.id,
				edit: this.edit,
			});
		} catch (error) {
			this.announce(editErrorMessage(error));
		}
	}
	#openLanguage(current: number): void {
		const select = this.#language.fields.get('language') as HTMLSelectElement;
		fillOptions(select, languageOptions(current));
		select.value = String(current || 1033);
		this.#language.error.textContent = '';
		this.#language.dialog.show();
		select.focus();
	}
	/** False when the edit was refused, whose reason the dialog shows, or its target is gone. */
	async #run(
		view: { error: HTMLElement; dialog: { close(): void } },
		patch: VisioTextDialogPatch,
		message: string,
	): Promise<boolean> {
		try {
			const { caret, rest } = this.#targets.splitCaretPatch(patch);
			if (Object.keys(rest).length) {
				const edits = this.#targets.edits(rest);
				if (!edits) {
					view.dialog.close();
					return false;
				}
				await this.controller.applyEdits(edits);
			}
			if (caret) {
				this.text()?.formatCaret(caret);
				if (!Object.keys(rest).length) return true;
			}
			this.announce(message);
			return true;
		} catch (error) {
			if (!isEditCancellation(error)) view.error.textContent = editErrorMessage(error);
			return false;
		}
	}
	async #applyDialog(button: string): Promise<void> {
		const view = this.#dialog!;
		if (button === 'Cancel') return view.dialog.close();
		const initial = this.#initial;
		if (!initial) return;
		const next = view.read(initial);
		const patch = visioTextDialogPatch(initial, next);
		view.error.textContent = '';
		view.busy(true);
		const applied =
			!Object.keys(patch).length || (await this.#run(view, patch, 'Updated text formatting.'));
		view.busy(false);
		if (!applied) return;
		const page = this.controller.state.document?.pages[this.controller.state.pageIndex];
		const shapes = page
			? this.#targets.shapes.map((shape) => visioFormattingShape(page, shape.id)).filter((s) => !!s)
			: [];
		if (page && shapes.length) this.#initial = this.#targets.take(page, shapes);
		if (button === 'OK') view.dialog.close();
	}
	async #applyLanguage(button: string): Promise<void> {
		if (button === 'Cancel') return this.#language.dialog.close();
		const language = Number(this.#language.value('language'));
		const label = visioTextLanguages(language).find(({ id }) => id === language)?.label ?? language;
		if (await this.#run(this.#language, { language }, `Marked the text as ${label}.`))
			this.#language.dialog.close();
	}
	#spelling(page: VisioPage): void {
		const state = this.controller.state;
		const selected = state.selectedShape;
		const texts: VisioShape[] = [];
		const visit = (shapes: readonly VisioShape[]) => {
			for (const shape of shapes) {
				if (shape.text.plainText.trim() && !shape.hidden) texts.push(shape);
				visit(shape.children);
			}
		};
		visit(page.shapes);
		const shape = texts.find((item) => item.id === selected?.id) ?? texts[0];
		if (!shape) {
			this.announce('This page has no shape text to check.');
			return;
		}
		if (this.proofing.providers().spelling) {
			void this.#spellingWithProvider(page);
			return;
		}
		if (shape.id !== selected?.id || state.selectedShapes.length !== 1)
			this.controller.selectShape({ id: shape.id, name: shape.name, pageId: page.id });
		this.reveal('edit', true);
		this.announce(
			`Spelling uses your browser's spell checker: misspelled words in "${shape.name || `Shape ${shape.id}`}" are underlined in the shape. Right-click a word for suggestions, then press Esc to keep the change. ${texts.length > 1 ? `${texts.length - 1} more shapes on this page have text.` : ''}`.trim(),
		);
	}
	wire(): () => void {
		const focus = (event: Event) => {
			const target = event.composedPath()[0];
			if (target instanceof HTMLTextAreaElement && target.matches(EDITOR)) this.#editor = target;
		};
		const pointer = (event: Event) => {
			// The box in front of the editor shows the same text.
			const target = event.target as Element | null;
			if (!target?.closest?.('.inline-text')) this.#editor = undefined;
		};
		this.root.addEventListener('focusin', focus);
		this.viewport.addEventListener('pointerdown', pointer, true);
		const disposeBlock = this.textBlock.wire();
		return () => {
			this.root.removeEventListener('focusin', focus);
			this.viewport.removeEventListener('pointerdown', pointer, true);
			disposeBlock();
			this.#dialog?.dialog.close();
			this.#language.dialog.close();
			this.#insert.close();
		};
	}
	render(state: ViewerState, pointerTool: boolean): void {
		if (!pointerTool) this.textBlock.exit();
		this.textBlock.render(state);
		// Without a document the controller may be destroyed: never read its generations then.
		if (!state.document) {
			this.#insert.close();
			this.#dialog?.dialog.close();
			this.#language.dialog.close();
		} else this.#insert.render();
		const { page, editing, formattable, single } = this.#state();
		if (state.document && this.#targets.stale) {
			const stale = !this.#dialog?.dialog.open && !this.#language.dialog.open;
			if (stale || !canEditDiagram(state) || state.loading) {
				this.#dialog?.dialog.close();
				this.#language.dialog.close();
			}
		}
		const set = (element: Element | null, disabled: string, title: string) => {
			if (!element) return;
			(element as RibbonCommand).disabled = !!disabled;
			element.setAttribute('title', disabled ? `${title}: ${disabled}` : title);
		};
		const reason = !editing ? 'Open a .vsdx file to edit text.' : '';
		const select = reason || (!formattable ? 'Select shapes with local text.' : '');
		for (const [launcher, label] of [
			['font-dialog', 'Font options (Text dialog)'],
			['paragraph-dialog', 'Paragraph options (Text dialog)'],
		] as const) {
			const group = this.root.querySelector(`office-ui-ribbon-group[launcher="${launcher}"]`);
			group?.toggleAttribute('launcher-disabled', !!select);
			group?.setAttribute('title', select ? `${label}: ${select}` : label);
		}
		const button = (id: string) => this.root.querySelector(`[command="${id}"]`);
		set(button('text-block'), reason || (!page ? 'Open a page.' : ''), 'Text Block (Ctrl+Shift+4)');
		button('text-block')?.setAttribute('pressed', String(this.textBlock.active));
		const one = reason || (!single ? 'Select one shape.' : '');
		set(button('symbol'), one, 'Symbol');
		set(button('field'), one, 'Field');
		const hasText = (shapes: readonly VisioShape[]): boolean =>
			shapes.some((shape) => !!shape.text.plainText.trim() || hasText(shape.children));
		set(
			button('spelling'),
			reason || (!page || !hasText(page.shapes) ? 'This page has no shape text.' : ''),
			this.proofing.providers().spelling ? 'Spelling (F7)' : 'Spelling (F7): browser spell checker',
		);
		set(button('thesaurus'), this.#thesaurusReason(), 'Thesaurus (Shift+F7)');
		set(button('translate'), this.#translateReason(), 'Translate');
		set(button('language'), select, 'Language');
	}
}
