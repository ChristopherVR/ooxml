import {
	Component,
	ElementRef,
	Input,
	Output,
	effect,
	inject,
	input,
	output,
	signal,
	untracked,
	type AfterViewInit,
	type OnDestroy,
	type OutputEmitterRef,
} from '@angular/core';
import {
	createBindingController,
	followStore,
	installHandle,
	signalInputs,
} from 'ooxml-ui/bindings';
import {
	mountFrameworkViewer,
	VIEWER_CONTRACT,
	VIEWER_HANDLE_OPTIONS,
	withEventEmitter,
	type FrameworkViewerOptions,
	type MountedViewer,
	type ViewerCallbacks,
	type ViewerEvents,
	type ViewerHandle,
	type ViewerProperties,
	type ViewerProps,
	type ViewerState,
} from './common';
import type { VisioViewerElement } from 'ooxml-ui/visio';

/**
 * Metadata the Angular compiler adds for a signal `input()`: this package is compiled without it
 * (Vite, JIT), so the decorator declares the field to Angular's runtime compiler, which then sets
 * the signal instead of assigning the field. `isSignal` is not in the public `Input` type.
 */
const SIGNAL = { isSignal: true } as Input;

/** The handle members, defined on the prototype from `VIEWER_CONTRACT.handle`. */
// oxlint-disable-next-line typescript/no-unsafe-declaration-merging -- members come from installHandle.
export interface VisioViewerComponent extends ViewerHandle {}
/**
 * Angular signal inputs, outputs, a state signal and lifecycle hooks over the one shared browser
 * binding. Templates bind exactly as before (`[zoom]`, `(documentChange)`, `setInput`).
 */
@Component({ selector: 'visio-viewer-host', standalone: true, template: '' })
// oxlint-disable-next-line typescript/no-unsafe-declaration-merging -- see the interface above.
export class VisioViewerComponent implements AfterViewInit, OnDestroy {
	@Input(SIGNAL) readonly document = input<ViewerProperties['document']>();
	@Input(SIGNAL) readonly pageIndex = input<number>();
	@Input(SIGNAL) readonly zoom = input<number>();
	@Input(SIGNAL) readonly showToolbar = input<boolean>();
	@Input(SIGNAL) readonly canEdit = input<boolean>();
	@Input(SIGNAL) readonly readOnly = input<boolean>();
	@Input(SIGNAL) readonly locale = input<string>();
	@Input(SIGNAL) readonly ribbonAddIns = input<ViewerProperties['ribbonAddIns']>();
	@Input(SIGNAL) readonly collaboration = input<ViewerProperties['collaboration']>();
	@Input(SIGNAL) readonly storage = input<ViewerProperties['storage']>();
	@Input(SIGNAL) readonly fileProviders = input<ViewerProperties['fileProviders']>();
	@Input(SIGNAL) readonly customization = input<ViewerProperties['customization']>();
	/** Host font files: drawn, printed and embedded in PDF (`<visio-viewer>.fonts`). */
	@Input(SIGNAL) readonly fonts = input<ViewerProperties['fonts']>();
	@Input(SIGNAL) readonly limits = input<ViewerProperties['limits']>();
	/** `light`, `dark` or `auto` (default): this viewer's own Office theme scope. */
	@Input(SIGNAL) readonly theme = input<ViewerProperties['theme']>();
	/** `--vv-*` colour overrides applied inline on the viewer. */
	@Input(SIGNAL) readonly themeColors = input<ViewerProperties['themeColors']>();
	@Input(SIGNAL) readonly events = input<ViewerCallbacks>();
	@Output() readonly documentLoad = output<ViewerEvents['document-load']>();
	@Output() readonly documentChange = output<ViewerEvents['document-change']>();
	@Output() readonly documentError = output<ViewerEvents['document-error']>();
	/** Unsaved changes appeared or were saved. */
	@Output() readonly dirtyChange = output<ViewerEvents['dirty-change']>();
	/** The drawing became editable (`edit`) or read-only (`view`). */
	@Output() readonly modeChange = output<ViewerEvents['mode-change']>();
	@Output() readonly pageChange = output<ViewerEvents['page-change']>();
	@Output() readonly zoomChange = output<ViewerEvents['zoom-change']>();
	@Output() readonly shapeSelect = output<ViewerEvents['shape-select']>();
	@Output() readonly selectionChange = output<ViewerEvents['selection-change']>();
	@Output() readonly ribbonAddIn = output<ViewerEvents['office-ribbon-add-in']>();
	@Output() readonly collaborationChange = output<ViewerEvents['collaboration-change']>();
	/** Notification only: to cancel a File command, return false from `events['file-command']`. */
	@Output() readonly fileCommand = output<ViewerEvents['file-command']>();
	/** The viewer is mounted; carries the handle (also this component's own members). */
	@Output() readonly ready = output<ViewerHandle>();
	private readonly host = inject<ElementRef<HTMLElement>>(ElementRef);
	private readonly bindingController = createBindingController<
		FrameworkViewerOptions,
		ViewerHandle,
		MountedViewer,
		VisioViewerElement,
		ViewerState
	>({
		handle: VIEWER_CONTRACT.handle,
		handleOptions: VIEWER_HANDLE_OPTIONS,
		mount: mountFrameworkViewer,
		contract: VIEWER_CONTRACT,
	});
	static {
		installHandle(
			this.prototype,
			VIEWER_CONTRACT.handle,
			(self) => self.bindingController.binding,
			VIEWER_HANDLE_OPTIONS,
		);
	}
	private readonly viewerState = signal<ViewerState | null>(null);
	/** Reactive viewer state as an Angular signal (`viewer.state()?.pageIndex`); `null` until mounted. */
	readonly state = this.viewerState.asReadonly();
	private readonly stopState = followStore(this.bindingController.state, (value) =>
		this.viewerState.set(value),
	);
	private readonly outputs = {
		'document-load': this.documentLoad,
		'document-change': this.documentChange,
		'document-error': this.documentError,
		'dirty-change': this.dirtyChange,
		'mode-change': this.modeChange,
		'page-change': this.pageChange,
		'zoom-change': this.zoomChange,
		'shape-select': this.shapeSelect,
		'selection-change': this.selectionChange,
		'office-ribbon-add-in': this.ribbonAddIn,
		'collaboration-change': this.collaborationChange,
		'file-command': this.fileCommand,
	} satisfies { [K in keyof ViewerEvents]: OutputEmitterRef<ViewerEvents[K]> };
	constructor() {
		// Inputs are signals: one effect forwards every change, after the view has mounted.
		effect(() => {
			const options = this.options();
			untracked(() => this.bindingController.update(options));
		});
	}
	private options(): FrameworkViewerOptions {
		const props: ViewerProps = {
			...signalInputs<ViewerProps>(VIEWER_CONTRACT, this),
			events: this.events(),
		};
		// The outputs are the lifecycle slots here (`dirtyChange`...), so none is passed twice.
		return {
			...withEventEmitter(props, (name, value) => {
				(this.outputs[name] as OutputEmitterRef<unknown>).emit(value);
			}),
			onReady: (handle: ViewerHandle) => this.ready.emit(handle),
		};
	}
	ngAfterViewInit() {
		this.bindingController.mount(
			this.host.nativeElement,
			untracked(() => this.options()),
		);
	}
	ngOnDestroy() {
		this.bindingController.destroy();
		this.stopState();
		this.viewerState.set(null);
	}
}
export type {
	ViewerState,
	ViewerHandle,
	ViewerCallbacks,
	ViewerOptions,
	ViewerEvents,
	VisioShapeSelection,
	CreateVsdxOptions,
	ViewerEditState,
	VsdxExportResult,
	RibbonAddInCommand,
	RibbonAddInGroup,
	RibbonAddInTab,
	FontUrlSource,
	HostFont,
	HostFontsOption,
	VisioViewerMode,
	VisioThemeMode,
	VisioThemeColors,
} from './common';

// A new shared property must also become an actual Angular input on this class.
const completeInputs: Record<
	Exclude<keyof ViewerProperties, keyof VisioViewerComponent>,
	never
> = {};
void completeInputs;
