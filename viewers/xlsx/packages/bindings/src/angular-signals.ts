// The Excel editor as an Angular component written with signals: signal `input()`s, `output()`s,
// a `model()` for `[(readOnly)]`, the editor state as a `state` signal and the imperative handle
// as `handle`. `SpreadsheetEditorComponent` (decorators) stays as it is for existing hosts.
import {
	Component,
	ElementRef,
	Input,
	Output,
	effect,
	inject,
	input,
	model,
	output,
	signal,
	untracked,
	type AfterViewInit,
	type OnDestroy,
} from '@angular/core';
import type { ImageProvider, Workbook, XlsxLoadLimits } from '@christophervr/xlsx-core';
import type { CloudFileProvider, DocumentStorage } from 'ooxml-core/embedding';
import type { GoogleFontsOption } from 'ooxml-core/text';
import type {
	EditorLocaleInput,
	EditorThemeMode,
	ExcelCustomization,
	FileCommandDetail,
	HostFontsOption,
	RibbonAddInCommandDetail,
	RibbonAddInTab,
	SelectionChangeDetail,
	WorkbookLoadDetail,
	XlsxCollaborationOptions,
	XlsxCollaborationState,
	XlsxEditorElement,
	XlsxEditorMode,
	XlsxThemeColors,
} from 'xlsx-web-component';
import { angularSignalOptions, createBindingController, followStore } from 'ooxml-ui/bindings';
import {
	EDITOR_CALLBACKS,
	EDITOR_CONTRACT,
	mountEditor,
	type EditorBinding,
	type EditorHandle,
	type EditorOptions,
	type SpreadsheetEditorState,
} from './index';

/**
 * The metadata Angular's compiler adds for a signal `input()` or `model()` field. This package is
 * not compiled by ngtsc, so without it a JIT-compiled host would not see the field as an input.
 */
const SignalInput = (): PropertyDecorator => Input({ isSignal: true } as Input);

@Component({ selector: 'spreadsheet-editor-signals', standalone: true, template: '' })
export class SpreadsheetEditorSignalsComponent implements AfterViewInit, OnDestroy {
	@SignalInput() readonly workbook = input<Workbook>();
	@SignalInput() readonly bytes = input<Uint8Array | ArrayBuffer>();
	@SignalInput() readonly src = input<string>();
	@SignalInput() readonly fileName = input<string>();
	/** `[(readOnly)]`: the update carries the host's switch, never a `viewer` role lock. */
	@SignalInput()
	@Output('readOnlyChange')
	readonly readOnly = model<boolean>(false);
	@SignalInput() readonly locale = input<EditorLocaleInput>('en');
	@SignalInput() readonly theme = input<EditorThemeMode>('auto');
	@SignalInput() readonly authorName = input<string>('Author');
	@SignalInput() readonly validateReplace = input<boolean>(false);
	@SignalInput() readonly showToolbar = input<boolean>(true);
	@SignalInput() readonly showFormulaBar = input<boolean>(true);
	@SignalInput() readonly hiddenActions = input<readonly string[]>([]);
	@SignalInput() readonly ribbonAddIns = input<readonly RibbonAddInTab[]>();
	@SignalInput() readonly themeColors = input<XlsxThemeColors>();
	@SignalInput() readonly collaboration = input<XlsxCollaborationOptions | null>();
	@SignalInput() readonly storage = input<DocumentStorage | null>();
	@SignalInput() readonly imageProvider = input<ImageProvider>();
	@SignalInput() readonly fileProviders = input<readonly CloudFileProvider[] | null>();
	@SignalInput() readonly googleFonts = input<GoogleFontsOption | null>();
	@SignalInput() readonly fonts = input<HostFontsOption>();
	@SignalInput() readonly limits = input<XlsxLoadLimits>();
	@SignalInput() readonly customization = input<ExcelCustomization | null>();

	@Output() readonly workbookChange = output<Workbook>();
	/** A file finished opening (not `newWorkbook()` or a `workbook` model). */
	@Output() readonly load = output<WorkbookLoadDetail>();
	@Output() readonly workbookError = output<Error>();
	/** The standard name for `workbookError`: the same `Error`, from the same event. */
	@Output() readonly error = output<Error>();
	@Output() readonly selectionChange = output<SelectionChangeDetail>();
	@Output() readonly dirtyChange = output<boolean>();
	@Output() readonly modeChange = output<XlsxEditorMode>();
	@Output() readonly zoomChange = output<number>();
	/** Cancelable: call `preventDefault()` on the emitted event to take a File command over. */
	@Output() readonly fileCommand = output<CustomEvent<FileCommandDetail>>();
	@Output() readonly workbookWarning = output<string[]>();
	@Output() readonly ribbonAction = output<{ id: string }>();
	@Output() readonly ribbonCustomize = output<string[]>();
	@Output() readonly sheetChange = output<{ index: number; name: string }>();
	@Output() readonly ribbonAddIn = output<RibbonAddInCommandDetail>();
	@Output() readonly collaborationChange = output<XlsxCollaborationState>();
	@Output() readonly ready = output<XlsxEditorElement>();

	private readonly host = inject<ElementRef<HTMLElement>>(ElementRef);
	private readonly controller = createBindingController<
		EditorOptions,
		EditorHandle,
		EditorBinding,
		XlsxEditorElement,
		SpreadsheetEditorState
	>({ handle: EDITOR_CONTRACT.handle, mount: mountEditor, contract: EDITOR_CONTRACT });
	/** The imperative handle (`load`, `save`, `undo`, `setZoom`, ...); reach it with `viewChild`. */
	readonly handle: EditorHandle = this.controller.handle;
	/** The editor's state as a signal: `null` before the view is initialised and after destroy. */
	readonly state = signal<SpreadsheetEditorState | null>(null);
	private readonly stopState = followStore(this.controller.state, (value) => this.state.set(value));

	constructor() {
		effect(() => this.controller.update(this.options()));
	}
	private options(): EditorOptions {
		return angularSignalOptions<EditorOptions>(EDITOR_CONTRACT, this, EDITOR_CALLBACKS);
	}
	ngAfterViewInit() {
		this.controller.mount(
			this.host.nativeElement,
			untracked(() => this.options()),
		);
	}
	ngOnDestroy() {
		this.controller.destroy();
		this.stopState();
		this.state.set(null);
	}
}
