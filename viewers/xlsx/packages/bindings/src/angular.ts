import {
	Component,
	ElementRef,
	EventEmitter,
	Input,
	Output,
	inject,
	signal,
	type AfterViewInit,
	type OnChanges,
	type OnDestroy,
} from '@angular/core';
import type { ImageProvider, Workbook, XlsxLoadLimits } from '@christophervr/xlsx-core';
import type { CloudFileProvider, DocumentStorage } from 'ooxml-core/embedding';
import type { GoogleFontsOption } from 'ooxml-core/text';
import type {
	EditorThemeMode,
	FileCommandDetail,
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
import { angularOutputs, followStore, installHandle } from 'ooxml-ui/bindings';
import {
	EDITOR_CALLBACKS,
	EDITOR_CONTRACT,
	createSpreadsheetEditorState,
	mountEditor,
	pickEditorProps,
	type EditorBinding,
	type EditorEventOptions,
	type EditorHandle,
	type SpreadsheetEditorState,
} from './index';

export { SpreadsheetEditorSignalsComponent } from './angular-signals';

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
	@Input() locale = 'en';
	@Input() theme: EditorThemeMode = 'auto';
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
	@Output() ready = new EventEmitter<XlsxEditorElement>();
	/**
	 * The editor's state (`dirty`, `mode`, `zoom`, `activeSheet`, `selection`, `canUndo`, ...) as a
	 * signal: `null` before the view is initialised and after destroy.
	 */
	readonly state = signal<SpreadsheetEditorState | null>(null);
	private host = inject<ElementRef<HTMLElement>>(ElementRef);
	private binding?: EditorBinding;
	private stopState?: () => void;
	static {
		installHandle(this.prototype, EDITOR_CONTRACT.handle, (self) => self.binding, {
			lenientGetters: true,
		});
	}
	private options() {
		return {
			...pickEditorProps(this),
			...angularOutputs<EditorEventOptions>(EDITOR_CONTRACT, this, EDITOR_CALLBACKS, {
				onLoad: (detail) => this.workbookLoad.emit(detail),
			}),
		};
	}
	ngAfterViewInit() {
		this.binding = mountEditor(this.host.nativeElement, this.options());
		const source = createSpreadsheetEditorState(this.binding);
		const stop = followStore(source.store, (value) => this.state.set(value));
		this.stopState = () => {
			stop();
			source.dispose();
			this.state.set(null);
		};
	}
	ngOnChanges() {
		this.binding?.update(this.options());
	}
	ngOnDestroy() {
		this.stopState?.();
		this.binding?.destroy();
	}
}
