import {
	Component,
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
} from '@angular/core';
import type { ClockFieldDefaults, DocumentModel, DocxLoadLimits } from 'docx-core';
import type { CloudFileProvider, DocumentStorage } from 'ooxml-core/embedding';
import type { signature } from 'ooxml-core/opc';
type PackageSigner = signature.PackageSigner;
import type {
	DocxCollaborationOptions,
	DocxCollaborationState,
	DocxDecoration,
	DocxDocumentLoadDetail,
	DocxEditorElement,
	DocxModeChangeDetail,
	LiveStatus,
	DocxFieldShading,
	EditorTheme,
	EditorThemeMode,
	DocxSelectionRange,
	FieldSelection,
	FileCommandDetail,
	HostFontsOption,
	PageChangeDetail,
	RibbonAction,
	RibbonActionInput,
	RibbonAddInCommandDetail,
	RibbonAddInTab,
	WordCustomization,
	ReadAloudOptions,
	ReviewDisplayMode,
	OnlineVideoSearchProvider,
	WordBuildingBlocksStore,
	WordFieldFileSource,
} from 'docx-web-component';
import {
	angularOutputs,
	createBindingController,
	followStore,
	installHandle,
} from 'ooxml-ui/bindings';
import { resolveDefaults } from 'ooxml-ui/bindings/defaults';
import { injectOfficeDefaults } from './angular-features';
import {
	EDITOR_CONTRACT,
	mountEditorBinding,
	pickEditorProps,
	type EditorBinding,
	type EditorHandle,
	type EditorOptions,
	type WordEditorState,
} from './index';

export { WordEditorSignalsComponent } from './angular-signals';
export {
	injectOfficeDefaults,
	injectWordAssistant,
	injectWordCollaboration,
	provideOfficeDefaults,
} from './angular-features';

/** The handle members, defined on the prototype from `EDITOR_CONTRACT.handle`. */
// oxlint-disable-next-line typescript/no-unsafe-declaration-merging -- members come from installHandle.
export interface WordEditorComponent extends Omit<EditorHandle, 'element'> {
	/** The `<docx-editor>` element; `undefined` before the view is initialised. */
	readonly element: DocxEditorElement | undefined;
}
/**
 * `<word-editor>`. Inputs and outputs are decorators (`@Input`, `EventEmitter`), so hosts may assign
 * inputs as properties and pipe outputs as observables; the state is a read-only signal (`state`),
 * and the handle members are on the instance and on `handle`. `<word-editor-signals>`
 * (`WordEditorSignalsComponent`) offers the same API as signal `input()`s and `output()`s.
 */
@Component({ selector: 'word-editor', standalone: true, template: '' })
// oxlint-disable-next-line typescript/no-unsafe-declaration-merging -- see the interface above.
export class WordEditorComponent implements AfterViewInit, OnChanges, OnDestroy {
	@Input() documentModel?: DocumentModel;
	@Input() readOnly = false;
	@Input() fileName?: string;
	@Input() reviewAuthor?: string;
	@Input() reviewDisplay?: ReviewDisplayMode;
	@Input() themeColors?: Partial<EditorTheme>;
	/** Default `en`, or the locale of `provideOfficeDefaults`. */
	@Input() locale?: string | undefined;
	/** Default `auto`, or the theme of `provideOfficeDefaults`. */
	@Input() theme?: EditorThemeMode | undefined;
	@Input() showThumbnails = false;
	@Input() atomicFields = false;
	@Input() highlightEditableControls = false;
	@Input() contentLockAllowsFormatting = false;
	@Input() fieldShading: DocxFieldShading = 'never';
	@Input() decorations: readonly DocxDecoration[] = [];
	@Input() readAloud?: ReadAloudOptions | null;
	@Input() showToolbar = true;
	@Input() hiddenActions: readonly RibbonActionInput[] = [];
	@Input() ribbonAddIns?: readonly RibbonAddInTab[];
	@Input() collaboration?: DocxCollaborationOptions | null;
	@Input() storage?: DocumentStorage | null;
	@Input() fileProviders?: readonly CloudFileProvider[] | null;
	@Input() onlineVideoHosts?: readonly string[] | null;
	@Input() onlineVideoSearch?: OnlineVideoSearchProvider | null;
	@Input() buildingBlocksStore?: WordBuildingBlocksStore | null;
	@Input() fieldFileSource?: WordFieldFileSource | null;
	@Input() documentSigner?: PackageSigner | null;
	@Input() fonts?: HostFontsOption;
	@Input() clockDefaults?: ClockFieldDefaults;
	@Input() limits?: DocxLoadLimits;
	@Input() customization?: WordCustomization | null;
	@Output() documentChange = new EventEmitter<DocumentModel>();
	@Output() documentError = new EventEmitter<Error>();
	@Output() documentWarning = new EventEmitter<string>();
	@Output() pageChange = new EventEmitter<PageChangeDetail>();
	@Output() dirtyChange = new EventEmitter<boolean>();
	/** Cancelable: call `preventDefault()` on the emitted event to take a File command over. */
	@Output() fileCommand = new EventEmitter<CustomEvent<FileCommandDetail>>();
	/** Pairs with `readOnly` for `[(readOnly)]`: the host's own switch, never a role lock. */
	@Output() readOnlyChange = new EventEmitter<boolean>();
	@Output() ribbonAction = new EventEmitter<RibbonAction>();
	@Output() ribbonCustomize = new EventEmitter<readonly string[]>();
	@Output() ribbonAddIn = new EventEmitter<RibbonAddInCommandDetail>();
	@Output() collaborationChange = new EventEmitter<DocxCollaborationState>();
	@Output() fieldSelect = new EventEmitter<FieldSelection>();
	@Output() selectionChange = new EventEmitter<DocxSelectionRange | null>();
	/** A document is shown and ready: loaded, opened from a cloud place or assigned as a model. */
	@Output() documentLoad = new EventEmitter<DocxDocumentLoadDetail>();
	/** Live changes of the open file started, or their state changed. */
	@Output() liveStatus = new EventEmitter<LiveStatus>();
	/** The zoom changed, in percent. */
	@Output() zoomChange = new EventEmitter<number>();
	/** The editing mode or the document view changed. */
	@Output() modeChange = new EventEmitter<DocxModeChangeDetail>();
	/** Once, with the handle, right after the editor is mounted. */
	@Output() ready = new EventEmitter<EditorHandle>();
	/** The shared name of `documentError`. */
	@Output() error = new EventEmitter<Error>();
	private readonly current = signal<WordEditorState | null>(null);
	/** The editor's reactive state; `null` before the view is initialised and after destroy. */
	readonly state = this.current.asReadonly();
	private host = inject<ElementRef<HTMLElement>>(ElementRef);
	private readonly controller = createBindingController<
		EditorOptions,
		EditorHandle,
		EditorBinding,
		DocxEditorElement,
		WordEditorState
	>({ handle: EDITOR_CONTRACT.handle, mount: mountEditorBinding, contract: EDITOR_CONTRACT });
	/** The handle as one object, the same members as the instance. */
	readonly handle: EditorHandle = this.controller.handle;
	private readonly stopState = followStore(this.controller.state, (value) =>
		this.current.set(value),
	);
	static {
		installHandle(this.prototype, EDITOR_CONTRACT.handle, (self) => self.controller?.binding, {
			lenientGetters: true,
		});
	}
	private readonly defaults = injectOfficeDefaults();
	constructor() {
		// `ngOnChanges` does not run when only the provider's defaults change.
		effect(() => {
			this.defaults();
			untracked(() => this.controller.update(this.options()));
		});
	}
	private options(): EditorOptions {
		return {
			...resolveDefaults(pickEditorProps(this), this.defaults()),
			// The shared `onLoad` would emit an output named `load`, the handle's `load(bytes)` here:
			// Angular hosts listen to `documentLoad`.
			...angularOutputs<EditorOptions>(EDITOR_CONTRACT, this, [], { onLoad: undefined }),
		};
	}
	ngAfterViewInit() {
		this.controller.mount(this.host.nativeElement, this.options());
	}
	ngOnChanges() {
		this.controller.update(this.options());
	}
	ngOnDestroy() {
		this.controller.destroy();
		this.stopState();
		this.current.set(null);
	}
}
