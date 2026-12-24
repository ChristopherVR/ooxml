// The Word editor as an Angular component written with signals: signal `input()`s, `output()`s,
// a `model()` for `[(readOnly)]`, the editor state as a read-only `state` signal and the
// imperative handle as `handle`. `WordEditorComponent` (decorators) stays as it is for existing
// hosts, which assign inputs as plain properties and pipe outputs as observables.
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
import type { ClockFieldDefaults, DocumentModel, DocxLoadLimits } from 'docx-core';
import type { CloudFileProvider, DocumentStorage } from 'ooxml-core/embedding';
import type { signature } from 'ooxml-core/opc';
import type {
	DocxCollaborationOptions,
	DocxCollaborationState,
	DocxDecoration,
	DocxDocumentLoadDetail,
	DocxEditorElement,
	DocxFieldShading,
	DocxModeChangeDetail,
	LiveStatus,
	DocxSelectionRange,
	EditorTheme,
	EditorThemeMode,
	FieldSelection,
	FileCommandDetail,
	HostFontsOption,
	OnlineVideoSearchProvider,
	PageChangeDetail,
	ReadAloudOptions,
	ReviewDisplayMode,
	RibbonAction,
	RibbonActionInput,
	RibbonAddInCommandDetail,
	RibbonAddInTab,
	WordBuildingBlocksStore,
	WordFieldFileSource,
	WordCustomization,
} from 'docx-web-component';
import { createBindingController, followStore } from 'ooxml-ui/bindings';
import {
	angularSignalOptions,
	signalInputDecorator,
	signalOutputDecorator,
} from 'ooxml-ui/bindings/angular';
import { resolveDefaults } from 'ooxml-ui/bindings/defaults';
import { injectOfficeDefaults } from './angular-features';
import {
	EDITOR_CONTRACT,
	mountEditorBinding,
	type EditorBinding,
	type EditorHandle,
	type EditorOptions,
	type WordEditorState,
} from './index';

type PackageSigner = signature.PackageSigner;

/**
 * The metadata Angular's compiler adds for a signal `input()` or `model()` field. This package is
 * not compiled by ngtsc, so without it a JIT-compiled host would not see the field as an input.
 */
const SignalInput = signalInputDecorator(Input);
const SignalOutput = signalOutputDecorator(Output);

/**
 * `<word-editor-signals>`: the same inputs, outputs and handle as `<word-editor>`, as signals.
 * Bind it in a template (`[locale]`, `[(readOnly)]`, `(documentChange)`) or with `setInput`; reach
 * the handle through `viewChild(WordEditorSignalsComponent)` and its `handle` field.
 */
@Component({ selector: 'word-editor-signals', standalone: true, template: '' })
export class WordEditorSignalsComponent implements AfterViewInit, OnDestroy {
	@SignalInput() readonly documentModel = input<DocumentModel>();
	/** `[(readOnly)]`: the update carries the host's own switch, never a role lock. */
	@SignalInput()
	@SignalOutput('readOnlyChange')
	readonly readOnly = model<boolean>(false);
	@SignalInput() readonly fileName = input<string>();
	@SignalInput() readonly reviewAuthor = input<string>();
	@SignalInput() readonly reviewDisplay = input<ReviewDisplayMode>();
	@SignalInput() readonly themeColors = input<Partial<EditorTheme>>();
	/** Default `en`, or the locale of `provideOfficeDefaults`. */
	@SignalInput() readonly locale = input<string>();
	/** Default `auto`, or the theme of `provideOfficeDefaults`. */
	@SignalInput() readonly theme = input<EditorThemeMode>();
	@SignalInput() readonly showThumbnails = input<boolean>(false);
	@SignalInput() readonly atomicFields = input<boolean>(false);
	@SignalInput() readonly highlightEditableControls = input<boolean>(false);
	@SignalInput() readonly contentLockAllowsFormatting = input<boolean>(false);
	@SignalInput() readonly fieldShading = input<DocxFieldShading>('never');
	@SignalInput() readonly decorations = input<readonly DocxDecoration[]>([]);
	@SignalInput() readonly readAloud = input<ReadAloudOptions | null>();
	@SignalInput() readonly showToolbar = input<boolean>(true);
	@SignalInput() readonly hiddenActions = input<readonly RibbonActionInput[]>([]);
	@SignalInput() readonly ribbonAddIns = input<readonly RibbonAddInTab[]>();
	@SignalInput() readonly collaboration = input<DocxCollaborationOptions | null>();
	@SignalInput() readonly storage = input<DocumentStorage | null>();
	@SignalInput() readonly fileProviders = input<readonly CloudFileProvider[] | null>();
	@SignalInput() readonly onlineVideoHosts = input<readonly string[] | null>();
	@SignalInput() readonly onlineVideoSearch = input<OnlineVideoSearchProvider | null>();
	@SignalInput() readonly buildingBlocksStore = input<WordBuildingBlocksStore | null>();
	@SignalInput() readonly fieldFileSource = input<WordFieldFileSource | null>();
	@SignalInput() readonly documentSigner = input<PackageSigner | null>();
	@SignalInput() readonly fonts = input<HostFontsOption>();
	@SignalInput() readonly clockDefaults = input<ClockFieldDefaults>();
	@SignalInput() readonly limits = input<DocxLoadLimits>();
	@SignalInput() readonly customization = input<WordCustomization | null>();

	// Each `output()` also carries `@SignalOutput()`: the metadata ngtsc would add, as for the inputs.
	@SignalOutput() readonly documentChange = output<DocumentModel>();
	@SignalOutput() readonly documentError = output<Error>();
	@SignalOutput() readonly documentWarning = output<string>();
	@SignalOutput() readonly pageChange = output<PageChangeDetail>();
	@SignalOutput() readonly dirtyChange = output<boolean>();
	/** Cancelable: call `preventDefault()` on the emitted event to take a File command over. */
	@SignalOutput() readonly fileCommand = output<CustomEvent<FileCommandDetail>>();
	@SignalOutput() readonly ribbonAction = output<RibbonAction>();
	@SignalOutput() readonly ribbonCustomize = output<readonly string[]>();
	@SignalOutput() readonly ribbonAddIn = output<RibbonAddInCommandDetail>();
	@SignalOutput() readonly collaborationChange = output<DocxCollaborationState>();
	@SignalOutput() readonly fieldSelect = output<FieldSelection>();
	@SignalOutput() readonly selectionChange = output<DocxSelectionRange | null>();
	/** A document is shown and ready: loaded, opened from a cloud place or assigned as a model. */
	@SignalOutput() readonly documentLoad = output<DocxDocumentLoadDetail>();
	/** Live changes of the open file started, or their state changed. */
	@SignalOutput() readonly liveStatus = output<LiveStatus>();
	/** The zoom changed, in percent. */
	@SignalOutput() readonly zoomChange = output<number>();
	/** The editing mode or the document view changed. */
	@SignalOutput() readonly modeChange = output<DocxModeChangeDetail>();
	/** Once, with the handle, right after the editor is mounted. */
	@SignalOutput() readonly ready = output<EditorHandle>();
	/** The shared name of `documentError`. */
	@SignalOutput() readonly error = output<Error>();

	private readonly host = inject<ElementRef<HTMLElement>>(ElementRef);
	private readonly controller = createBindingController<
		EditorOptions,
		EditorHandle,
		EditorBinding,
		DocxEditorElement,
		WordEditorState
	>({ handle: EDITOR_CONTRACT.handle, mount: mountEditorBinding, contract: EDITOR_CONTRACT });
	/** The imperative handle (`load`, `save`, `undo`, `setZoom`, ...); reach it with `viewChild`. */
	readonly handle: EditorHandle = this.controller.handle;
	private readonly current = signal<WordEditorState | null>(null);
	/** The editor's state: `null` before the view is initialised and after destroy. */
	readonly state = this.current.asReadonly();
	private readonly stopState = followStore(this.controller.state, (value) =>
		this.current.set(value),
	);

	private readonly defaults = injectOfficeDefaults();

	constructor() {
		// Reads every input and the defaults, so any change forwards the options; ignored until mounted.
		effect(() => this.controller.update(this.options()));
	}
	private options(): EditorOptions {
		// The shared `onLoad` would emit an output named `load`, the handle's `load(bytes)` on the
		// decorator component: both components carry it as `documentLoad`.
		return resolveDefaults(
			angularSignalOptions<EditorOptions>(EDITOR_CONTRACT, this, [], { onLoad: undefined }),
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
		this.current.set(null);
	}
}
