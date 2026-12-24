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
	LiveStatus,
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
import { createBindingController, followStore } from 'ooxml-ui/bindings';
import { resolveDefaults } from 'ooxml-ui/bindings/defaults';
import {
	angularSignalOptions,
	signalInputDecorator,
	signalOutputDecorator,
} from 'ooxml-ui/bindings/angular';
import { injectOfficeDefaults } from './angular-defaults';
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
const SignalInput = signalInputDecorator(Input);
const SignalOutput = signalOutputDecorator(Output);

@Component({ selector: 'spreadsheet-editor-signals', standalone: true, template: '' })
export class SpreadsheetEditorSignalsComponent implements AfterViewInit, OnDestroy {
	@SignalInput() readonly workbook = input<Workbook>();
	@SignalInput() readonly bytes = input<Uint8Array | ArrayBuffer>();
	@SignalInput() readonly src = input<string>();
	@SignalInput() readonly fileName = input<string>();
	/** `[(readOnly)]`: the update carries the host's switch, never a `viewer` role lock. */
	@SignalInput()
	@SignalOutput('readOnlyChange')
	readonly readOnly = model<boolean>(false);
	/** Unset: the `provideOfficeDefaults` value, else `en`. */
	@SignalInput() readonly locale = input<EditorLocaleInput>();
	/** Unset: the `provideOfficeDefaults` value, else `auto`. */
	@SignalInput() readonly theme = input<EditorThemeMode>();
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

	@SignalOutput() readonly workbookChange = output<Workbook>();
	/** A file finished opening (not `newWorkbook()` or a `workbook` model). */
	@SignalOutput() readonly load = output<WorkbookLoadDetail>();
	@SignalOutput() readonly workbookError = output<Error>();
	/** The standard name for `workbookError`: the same `Error`, from the same event. */
	@SignalOutput() readonly error = output<Error>();
	@SignalOutput() readonly selectionChange = output<SelectionChangeDetail>();
	@SignalOutput() readonly dirtyChange = output<boolean>();
	@SignalOutput() readonly modeChange = output<XlsxEditorMode>();
	@SignalOutput() readonly zoomChange = output<number>();
	/** Cancelable: call `preventDefault()` on the emitted event to take a File command over. */
	@SignalOutput() readonly fileCommand = output<CustomEvent<FileCommandDetail>>();
	@SignalOutput() readonly workbookWarning = output<string[]>();
	@SignalOutput() readonly ribbonAction = output<{ id: string }>();
	@SignalOutput() readonly ribbonCustomize = output<string[]>();
	@SignalOutput() readonly sheetChange = output<{ index: number; name: string }>();
	@SignalOutput() readonly ribbonAddIn = output<RibbonAddInCommandDetail>();
	@SignalOutput() readonly collaborationChange = output<XlsxCollaborationState>();
	@SignalOutput() readonly liveStatus = output<LiveStatus>();
	@SignalOutput() readonly ready = output<XlsxEditorElement>();

	private readonly host = inject<ElementRef<HTMLElement>>(ElementRef);
	private readonly defaults = injectOfficeDefaults();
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
		return resolveDefaults(
			angularSignalOptions<EditorOptions>(EDITOR_CONTRACT, this, EDITOR_CALLBACKS),
			this.defaults(),
		);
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
