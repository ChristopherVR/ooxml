import {
	Component,
	DestroyRef,
	ElementRef,
	EventEmitter,
	Input,
	Output,
	effect,
	inject,
	signal,
	untracked,
	type AfterViewInit,
	type OnChanges,
	type OnDestroy,
	type Signal,
} from '@angular/core';
import type { ImageProvider, Workbook, XlsxLoadLimits } from '@christophervr/xlsx-core';
import type { CloudFileProvider, DocumentStorage } from 'ooxml-core/embedding';
import type { GoogleFontsOption } from 'ooxml-core/text';
import type {
	EditorThemeMode,
	FileCommandDetail,
	LiveStatus,
	RibbonAddInCommandDetail,
	RibbonAddInTab,
	SelectionChangeDetail,
	WorkbookLoadDetail,
	XlsxCollaborationOptions,
	XlsxCollaborationState,
	XlsxEditorElement,
	XlsxEditorMode,
	XlsxThemeColors,
	ExcelCustomization,
	HostFontsOption,
} from 'xlsx-web-component';
import {
	angularOutputs,
	createBindingController,
	followStore,
	installHandle,
} from 'ooxml-ui/bindings';
import {
	injectEditorAssistant,
	type AssistantState,
	type EditorAssistantOptions,
} from 'ooxml-ui/bindings/assistant';
import {
	injectEditorCollaboration,
	type EditorCollaborationState,
} from 'ooxml-ui/bindings/collaboration';
import { resolveDefaults } from 'ooxml-ui/bindings/defaults';
import { injectOfficeDefaults } from './angular-defaults';
import {
	EDITOR_CALLBACKS,
	EDITOR_CONTRACT,
	mountEditor,
	pickEditorProps,
	type EditorBinding,
	type EditorEventOptions,
	type EditorHandle,
	type EditorOptions,
	type SpreadsheetEditorState,
} from './index';

export { SpreadsheetEditorSignalsComponent } from './angular-signals';
export { injectOfficeDefaults, provideOfficeDefaults } from './angular-defaults';

/** The handle members, defined on the prototype from `EDITOR_CONTRACT.handle`. */
// oxlint-disable-next-line typescript/no-unsafe-declaration-merging -- members come from installHandle.
export interface SpreadsheetEditorComponent extends Omit<EditorHandle, 'element'> {
	/** The `<xlsx-editor>` element; `undefined` before the view is initialised. */
	readonly element: XlsxEditorElement | undefined;
}
@Component({ selector: 'spreadsheet-editor', standalone: true, template: '' })
// oxlint-disable-next-line typescript/no-unsafe-declaration-merging -- see the interface above.
export class SpreadsheetEditorComponent implements AfterViewInit, OnChanges, OnDestroy {
	@Input() workbook?: Workbook;
	@Input() bytes?: Uint8Array | ArrayBuffer;
	@Input() src?: string;
	@Input() fileName?: string;
	@Input() readOnly = false;
	/** Unset: the `provideOfficeDefaults` value, else `en`. */
	@Input() locale?: string | undefined;
	/** Unset: the `provideOfficeDefaults` value, else `auto`. */
	@Input() theme?: EditorThemeMode | undefined;
	@Input() authorName = 'Author';
	@Input() validateReplace = false;
	@Input() showToolbar = true;
	@Input() showFormulaBar = true;
	@Input() hiddenActions: readonly string[] = [];
	@Input() ribbonAddIns?: readonly RibbonAddInTab[];
	@Input() themeColors?: XlsxThemeColors;
	@Input() collaboration?: XlsxCollaborationOptions | null;
	@Input() storage?: DocumentStorage | null;
	@Input() imageProvider?: ImageProvider;
	@Input() fileProviders?: readonly CloudFileProvider[] | null;
	@Input() googleFonts?: GoogleFontsOption | null;
	@Input() fonts?: HostFontsOption;
	@Input() limits?: XlsxLoadLimits;
	@Input() customization?: ExcelCustomization | null;
	@Output() workbookChange = new EventEmitter<Workbook>();
	/**
	 * A file finished opening (not `newWorkbook()` or a `workbook` model): the `onLoad` callback of
	 * the other bindings, renamed because `load` is the handle's method on this class.
	 */
	@Output() workbookLoad = new EventEmitter<WorkbookLoadDetail>();
	@Output() workbookError = new EventEmitter<Error>();
	/** The standard name for `workbookError`: the same `Error`, from the same event. */
	@Output() error = new EventEmitter<Error>();
	@Output() selectionChange = new EventEmitter<SelectionChangeDetail>();
	@Output() dirtyChange = new EventEmitter<boolean>();
	/**
	 * Pairs with `readOnly` for `[(readOnly)]` two-way binding. It carries the host's own switch and
	 * fires only when that changes, so a collaboration `viewer` role lock is never written back.
	 */
	@Output() readOnlyChange = new EventEmitter<boolean>();
	/** The effective mode, `edit` or `view`, flipped. */
	@Output() modeChange = new EventEmitter<XlsxEditorMode>();
	/** The shown sheet's zoom changed, in percent. */
	@Output() zoomChange = new EventEmitter<number>();
	/** Cancelable: call `preventDefault()` on the emitted event to take a File command over. */
	@Output() fileCommand = new EventEmitter<CustomEvent<FileCommandDetail>>();
	@Output() workbookWarning = new EventEmitter<string[]>();
	@Output() ribbonAction = new EventEmitter<{ id: string }>();
	@Output() ribbonCustomize = new EventEmitter<string[]>();
	@Output() sheetChange = new EventEmitter<{ index: number; name: string }>();
	@Output() ribbonAddIn = new EventEmitter<RibbonAddInCommandDetail>();
	@Output() collaborationChange = new EventEmitter<XlsxCollaborationState>();
	/** The state of live changes changed (saved, saving, waiting for a locked file, in conflict). */
	@Output() liveStatus = new EventEmitter<LiveStatus>();
	@Output() ready = new EventEmitter<XlsxEditorElement>();
	/**
	 * The editor's state (`dirty`, `mode`, `zoom`, `activeSheet`, `selection`, `canUndo`, ...) as a
	 * signal: `null` before the view is initialised and after destroy.
	 */
	readonly state = signal<SpreadsheetEditorState | null>(null);
	private host = inject<ElementRef<HTMLElement>>(ElementRef);
	private readonly defaults = injectOfficeDefaults();
	private readonly controller = createBindingController<
		EditorOptions,
		EditorHandle,
		EditorBinding,
		XlsxEditorElement,
		SpreadsheetEditorState
	>({ handle: EDITOR_CONTRACT.handle, mount: mountEditor, contract: EDITOR_CONTRACT });
	/** The imperative handle as one object; the same members are on the component itself. */
	readonly handle: EditorHandle = this.controller.handle;
	private readonly stopState = followStore(this.controller.state, (value) => this.state.set(value));
	private binding?: EditorBinding;
	static {
		installHandle(this.prototype, EDITOR_CONTRACT.handle, (self) => self.binding, {
			lenientGetters: true,
		});
	}
	constructor() {
		// `ngOnChanges` does not run when only the provided defaults change.
		effect(() => {
			this.defaults();
			untracked(() => this.controller.update(this.options()));
		});
	}
	private options(): EditorOptions {
		return {
			...resolveDefaults(pickEditorProps(this), this.defaults()),
			...angularOutputs<EditorEventOptions>(EDITOR_CONTRACT, this, EDITOR_CALLBACKS, {
				onLoad: (detail) => this.workbookLoad.emit(detail),
			}),
		};
	}
	ngAfterViewInit() {
		this.binding = this.controller.mount(this.host.nativeElement, this.options());
	}
	ngOnChanges() {
		this.controller.update(this.options());
	}
	ngOnDestroy() {
		this.controller.destroy();
		this.stopState();
	}
}

const angular = { signal, effect, untracked, inject, DestroyRef };

/**
 * Collaboration for the host's own Share button, status and people list: a `state` signal for the
 * editor a `viewChild` signal holds (either Excel component), with `join`, `leave` and `reconnect`.
 * Call it in an injection context, such as a field initialiser. `join` waits for the editor, a
 * remounted editor joins again, and destroying the calling component does not leave the room. The
 * `collaboration` input wins over `join`.
 *
 * ```ts
 * readonly editor = viewChild(SpreadsheetEditorComponent);
 * readonly sharing = injectExcelCollaboration(this.editor);
 * ```
 */
export function injectExcelCollaboration(editor: () => unknown) {
	const bound = injectEditorCollaboration<XlsxCollaborationOptions>(angular, editor);
	return { ...bound, state: bound.state as Signal<EditorCollaborationState> };
}

/**
 * Bring your own assistant for the editor a `viewChild` signal holds: send `describe()` to your
 * model, hand its tool calls to `call()` and show `state().pending` for a person to `approve` or
 * `reject`. `options` is read in an effect, so it may read signals. Call it in an injection context;
 * destroying the calling component rejects what is pending. An approved edit opens the changed
 * workbook, so undo history and selection are lost.
 */
export function injectExcelAssistant(
	editor: () => unknown,
	options?: () => EditorAssistantOptions,
) {
	// Not spread: `bridge` is a getter.
	const bound = injectEditorAssistant(angular, 'xlsx', editor, options);
	return Object.assign(bound, { state: bound.state as Signal<AssistantState> });
}
