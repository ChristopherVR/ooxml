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
import { createBindingController, followStore, installHandle } from 'ooxml-ui/bindings';
import { NO_DEFAULTS } from 'ooxml-ui/bindings/defaults';
import type { VisioViewerElement } from 'ooxml-ui/visio';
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
	type ViewerState,
} from './common';

/** The handle members, defined on the prototype from `VIEWER_CONTRACT.handle`. */
// oxlint-disable-next-line typescript/no-unsafe-declaration-merging -- members come from installHandle.
export interface VisioViewerComponent extends ViewerHandle {}
/**
 * Angular `@Input`/`@Output` and lifecycle wiring over the one shared browser binding: inputs are
 * plain assignable fields, outputs are `EventEmitter`s (RxJS-pipeable) and `ngOnChanges` forwards
 * every change. `VisioViewerSignalsComponent` is the same viewer written with signals.
 */
@Component({ selector: 'visio-viewer-host', standalone: true, template: '' })
// oxlint-disable-next-line typescript/no-unsafe-declaration-merging -- see the interface above.
export class VisioViewerComponent implements AfterViewInit, OnChanges, OnDestroy {
	@Input() document?: ViewerProperties['document'];
	@Input() pageIndex?: number;
	@Input() zoom?: number;
	@Input() showToolbar?: boolean;
	@Input() canEdit?: boolean;
	@Input() readOnly?: boolean;
	@Input() locale?: string;
	@Input() ribbonAddIns?: ViewerProperties['ribbonAddIns'];
	@Input() collaboration?: ViewerProperties['collaboration'];
	@Input() storage?: ViewerProperties['storage'];
	@Input() fileProviders?: ViewerProperties['fileProviders'];
	@Input() customization?: ViewerProperties['customization'];
	/** Host font files: drawn, printed and embedded in PDF (`<visio-viewer>.fonts`). */
	@Input() fonts?: ViewerProperties['fonts'];
	@Input() limits?: ViewerProperties['limits'];
	/** `light`, `dark` or `auto` (default): this viewer's own Office theme scope. */
	@Input() theme?: ViewerProperties['theme'];
	/** `--vv-*` colour overrides applied inline on the viewer. */
	@Input() themeColors?: ViewerProperties['themeColors'];
	@Input() events?: ViewerCallbacks;
	@Output() documentLoad = new EventEmitter<ViewerEvents['document-load']>();
	@Output() documentChange = new EventEmitter<ViewerEvents['document-change']>();
	@Output() documentError = new EventEmitter<ViewerEvents['document-error']>();
	/** Unsaved changes appeared or were saved. */
	@Output() dirtyChange = new EventEmitter<ViewerEvents['dirty-change']>();
	/** The drawing became editable (`edit`) or read-only (`view`). */
	@Output() modeChange = new EventEmitter<ViewerEvents['mode-change']>();
	@Output() pageChange = new EventEmitter<ViewerEvents['page-change']>();
	@Output() zoomChange = new EventEmitter<ViewerEvents['zoom-change']>();
	@Output() shapeSelect = new EventEmitter<ViewerEvents['shape-select']>();
	@Output() selectionChange = new EventEmitter<ViewerEvents['selection-change']>();
	@Output() ribbonAddIn = new EventEmitter<ViewerEvents['office-ribbon-add-in']>();
	@Output() collaborationChange = new EventEmitter<ViewerEvents['collaboration-change']>();
	/** What AutoSave does with the open drawing, when its storage offers live changes. */
	@Output() liveStatus = new EventEmitter<ViewerEvents['live-status']>();
	/** Notification only: to cancel a File command, return false from `events['file-command']`. */
	@Output() fileCommand = new EventEmitter<ViewerEvents['file-command']>();
	/** The viewer is mounted; carries the handle (also this component's own members). */
	@Output() ready = new EventEmitter<ViewerHandle>();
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
		// `ngOnChanges` does not run when only the provider's defaults change. Without a provider
		// nothing is forwarded here, so a field assigned in code still waits for `ngOnChanges`.
		effect(() => {
			if (this.defaults() === NO_DEFAULTS) return;
			untracked(() => this.bindingController.update(this.options()));
		});
	}
	private options(): FrameworkViewerOptions {
		return angularViewerOptions(this, this.outputs, this.ready, this.defaults());
	}
	ngAfterViewInit() {
		this.bindingController.mount(this.host.nativeElement, this.options());
	}
	ngOnChanges() {
		this.bindingController.update(this.options());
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

export { VisioViewerSignalsComponent } from './angular-signals';
export * from './angular-features';
export * from './features';
