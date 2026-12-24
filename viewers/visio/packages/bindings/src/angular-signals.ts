// The Visio viewer written with Angular signals; `VisioViewerComponent` (`angular.ts`) keeps the
// decorator API (`@Input` fields, `EventEmitter` outputs, `ngOnChanges`) for existing hosts.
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
} from '@angular/core';
import { createBindingController, followStore, installHandle } from 'ooxml-ui/bindings';
import {
	signalInputDecorator,
	signalOutputDecorator,
	signalInputs,
} from 'ooxml-ui/bindings/angular';
import { injectOfficeDefaults } from './angular-features';
import { angularViewerOptions, type ViewerOutputs } from './angular-options';
import {
	mountFrameworkViewer,
	VIEWER_CONTRACT,
	VIEWER_HANDLE_OPTIONS,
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
 * the signal instead of assigning the field.
 */
const SignalInput = signalInputDecorator(Input);
const SignalOutput = signalOutputDecorator(Output);

/** The handle members, defined on the prototype from `VIEWER_CONTRACT.handle`. */
// oxlint-disable-next-line typescript/no-unsafe-declaration-merging -- members come from installHandle.
export interface VisioViewerSignalsComponent extends ViewerHandle {}
/**
 * The Visio viewer as an Angular component written with signals: signal `input()`s, `output()`s,
 * a read-only `state` signal and the handle. Templates bind it like `VisioViewerComponent`
 * (`[zoom]`, `(documentChange)`, `setInput`); inputs are signals, so code cannot assign them, and
 * outputs are `OutputEmitterRef`s (`subscribe`, or `outputToObservable` for RxJS).
 */
@Component({ selector: 'visio-viewer-signals', standalone: true, template: '' })
// oxlint-disable-next-line typescript/no-unsafe-declaration-merging -- see the interface above.
export class VisioViewerSignalsComponent implements AfterViewInit, OnDestroy {
	@SignalInput() readonly document = input<ViewerProperties['document']>();
	@SignalInput() readonly pageIndex = input<number>();
	@SignalInput() readonly zoom = input<number>();
	@SignalInput() readonly showToolbar = input<boolean>();
	@SignalInput() readonly canEdit = input<boolean>();
	@SignalInput() readonly readOnly = input<boolean>();
	@SignalInput() readonly locale = input<string>();
	@SignalInput() readonly ribbonAddIns = input<ViewerProperties['ribbonAddIns']>();
	@SignalInput() readonly collaboration = input<ViewerProperties['collaboration']>();
	@SignalInput() readonly storage = input<ViewerProperties['storage']>();
	@SignalInput() readonly fileProviders = input<ViewerProperties['fileProviders']>();
	@SignalInput() readonly customization = input<ViewerProperties['customization']>();
	/** Host font files: drawn, printed and embedded in PDF (`<visio-viewer>.fonts`). */
	@SignalInput() readonly fonts = input<ViewerProperties['fonts']>();
	@SignalInput() readonly limits = input<ViewerProperties['limits']>();
	/** `light`, `dark` or `auto` (default): this viewer's own Office theme scope. */
	@SignalInput() readonly theme = input<ViewerProperties['theme']>();
	/** `--vv-*` colour overrides applied inline on the viewer. */
	@SignalInput() readonly themeColors = input<ViewerProperties['themeColors']>();
	@SignalInput() readonly events = input<ViewerCallbacks>();
	@SignalOutput() readonly documentLoad = output<ViewerEvents['document-load']>();
	@SignalOutput() readonly documentChange = output<ViewerEvents['document-change']>();
	@SignalOutput() readonly documentError = output<ViewerEvents['document-error']>();
	/** Unsaved changes appeared or were saved. */
	@SignalOutput() readonly dirtyChange = output<ViewerEvents['dirty-change']>();
	/** The drawing became editable (`edit`) or read-only (`view`). */
	@SignalOutput() readonly modeChange = output<ViewerEvents['mode-change']>();
	@SignalOutput() readonly pageChange = output<ViewerEvents['page-change']>();
	@SignalOutput() readonly zoomChange = output<ViewerEvents['zoom-change']>();
	@SignalOutput() readonly shapeSelect = output<ViewerEvents['shape-select']>();
	@SignalOutput() readonly selectionChange = output<ViewerEvents['selection-change']>();
	@SignalOutput() readonly ribbonAddIn = output<ViewerEvents['office-ribbon-add-in']>();
	@SignalOutput() readonly collaborationChange = output<ViewerEvents['collaboration-change']>();
	/** What AutoSave does with the open drawing, when its storage offers live changes. */
	@SignalOutput() readonly liveStatus = output<ViewerEvents['live-status']>();
	/** Notification only: to cancel a File command, return false from `events['file-command']`. */
	@SignalOutput() readonly fileCommand = output<ViewerEvents['file-command']>();
	/** The viewer is mounted; carries the handle (also this component's own members). */
	@SignalOutput() readonly ready = output<ViewerHandle>();
	private readonly host = inject<ElementRef<HTMLElement>>(ElementRef);
	private readonly defaults = injectOfficeDefaults();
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
	/** The imperative handle as one object (the component itself has the same members). */
	readonly handle: ViewerHandle = this.bindingController.handle;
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
	private readonly outputs: ViewerOutputs = {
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
		'live-status': this.liveStatus,
		'file-command': this.fileCommand,
	};
	constructor() {
		// Inputs and the provider's defaults are signals: one effect forwards every change, after the view has mounted.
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
		return angularViewerOptions(props, this.outputs, this.ready, this.defaults());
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

// A new shared property must also become a signal input on this class.
const completeSignalInputs: Record<
	Exclude<keyof ViewerProperties, keyof VisioViewerSignalsComponent>,
	never
> = {};
void completeSignalInputs;
