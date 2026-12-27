import type { FileRecovery } from '../files/file-recovery';
import { clearSaveNotice } from '../files/save-conflicts';
import {
	resolveActiveContent,
	type CloudFileProvider,
	type DocumentStorage,
} from 'ooxml-core/embedding';
/**
 * The editor's state and the `EditorContext` every UI module receives: the workbook and its edit
 * session, the active sheet and selection, the command and dialog registries, and the public
 * event plumbing. The element (component.ts) owns one EditorCore; the shell (editor-shell.ts)
 * builds the DOM around it.
 */
import {
	worksheetModulePlan,
	approximateMeasure,
	bindWorksheetModules,
	calculateOnOpen,
	type CalcExternalProviders,
	createEditSession,
	type EditSession,
	type FontView,
	type ImageProvider,
	cellError,
	needsCalculationOnOpen,
	prepareWorkbookFormulas,
	type Workbook,
	type WorkbookChange,
	type XlsxLoadLimits,
	type Worksheet,
	workbookFontFamily,
	workbookModulePlan,
} from 'ooxml-core/xlsx';
import {
	activeView,
	auditState,
	createCommandRegistry,
	editBridge,
	type CommandRegistry,
} from 'ooxml-core/xlsx/ui';
import type {
	EditorContext,
	GridController,
	Selection,
	SelectionModel,
	WindowPlace,
	WindowViews,
} from 'ooxml-core/xlsx/ui';
import { attachCopyGate } from './copy-gate';
import { createDialogRegistry, type DialogRegistry } from 'ooxml-core/xlsx/ui';
import { DirtyState } from 'ooxml-core/xlsx/ui';
import { CalculatedSheets } from './calculated-sheets';
import { emit, emitEvent } from './events';
import { DEFAULT_AUTHOR_NAME, DEFAULT_FILE_NAME } from './editor-attributes';
import {
	loadEditorStrings,
	normalizeEditorLocale,
	sheetBaseName,
	STRINGS,
	translator,
	type EditorLocale,
} from 'ooxml-core/xlsx/ui';
import {
	activeRef,
	createSelectionModel,
	initialSelection,
	selectionRef,
	SheetSelections,
	shownSheetIndex,
} from 'ooxml-core/xlsx/ui';
import type { CalculationMode } from './backstage';
import type { WorkbookWindows } from './windows/controller';
import type { SurfaceHostActions } from './surface-actions';
import { CalcPreparation } from './calc-preparation';
import { CalcSlices, FIRST_SLICE_MS } from './calc-slices';
import { DEFAULT_OPEN_LIMITS } from './workbook-opener';
import { savedErrorRules } from './error-rules';
import { XlsxWebfonts } from './webfonts';
import { XlsxHostFonts } from './host-fonts';
import { collaborationFor, type XlsxCollaboration } from './collaboration';
import { XlsxLiveChanges } from './live-changes';
import type { EditorThemeMode, XlsxTheme } from './theme';
import type { ExcelCustomization } from 'ooxml-core/xlsx/ui';
import { provideContextMenuHost } from './context-menu/host-api';
import { openWorkflow, workflowAvailable } from './host-open';
import { ProductVba } from '../vba/product';
import { canEditNow, commitPending } from './host-workflows';
import { workbookVbaSource } from './vba-source';
import { linkedMacroRun, linkedMacrosAllowed } from './linked-macro-run';
import type { LinkedMacros } from './linked-macros';
import {
	EMPTY_EXCEL_CUSTOMIZATION,
	provideCustomization,
	resolveExcelCustomization,
	type ResolvedExcelCustomization,
} from './customization';

/** What the shell exposes back to the core (filled in when the element connects). */
export interface ShellHooks {
	render(): void;
	toast(message: string, kind?: 'info' | 'warning' | 'error'): void;
	relocalize(): void;
}

/** The undo labels of the edits that copy a sheet, for which Excel raises no NewSheet. */
const SHEET_COPIES = ['Duplicate sheet', 'Copy sheet'];

export class EditorCore {
	readonly vba: ProductVba;
	vbaNotices?: HTMLElement;
	/** The workbooks opened for one of their macros; none before the user opened the first. */
	linkedMacros: LinkedMacros | undefined;
	/** One Application for this workbook's macros and those of the linked ones. */
	vbaApplication = { enableEvents: true };
	recovery?: FileRecovery;
	workbook: Workbook | undefined;
	session: EditSession | undefined;
	activeSheet = 0;
	/**
	 * Effective: the host's `readOnly`, a collaboration `viewer` role, or `capabilities.edit` off.
	 * Each lock is kept on its own, so lifting one never lifts another.
	 */
	readOnly = false;
	#hostReadOnly = false;
	#roleReadOnly = false;
	#fileReadOnly = false;
	#reportedHost = false;
	/** The zoom last announced with `zoom-change`; a new editor starts at 100%. */
	#reportedZoom = 100;
	/** The host's `customization` object, as given, and its resolution. */
	customizationInput: ExcelCustomization | null = null;
	customization: ResolvedExcelCustomization = EMPTY_EXCEL_CUSTOMIZATION;
	locale: EditorLocale = 'en';
	authorName = DEFAULT_AUTHOR_NAME;
	fileName = DEFAULT_FILE_NAME;
	theme: EditorThemeMode = 'auto';
	showToolbar = true;
	showFormulaBar = true;
	/** Replace and Replace All check data validation (`validateReplace`); Excel's do not. */
	validateReplace = false;
	themeColors: Partial<XlsxTheme> = {};
	appliedThemeVars: string[] = [];
	hiddenActions: string[] = [];
	loadGeneration = 0;
	/** Counts the files shown; an edited copy of the open one (`replaceContent`) is the same file. */
	fileGeneration = 0;
	/** Counts the edits, so content read meanwhile is never shown over one (`replaceContent`). */
	revision = 0;
	loading = false;
	savePassword: string | undefined;
	/** Retain the need for encryption, never the password used to open the file. */
	openedEncrypted = false;
	shell: ShellHooks | undefined;
	/** Host callbacks that stand in for dialogs when the editor mounts without application UI. */
	surfaceActions: SurfaceHostActions = {};
	/** Where File > Save and Open go instead of a download and the file picker (`storage`). */
	storage: DocumentStorage | undefined = undefined;
	/**
	 * The storage of the workbook opened from a cloud place (File > Open > OneDrive): Save and
	 * Save As go there instead of `storage`, until another workbook is shown.
	 */
	fileStorage: DocumentStorage | undefined = undefined;
	/**
	 * File > New started this workbook and the host's storage has not stored it yet. Its saves go out
	 * as Save As, so a host never writes it over the file that was open before. A new name or an
	 * assigned model does not end this (hosts echo the model back and rename the old file late).
	 */
	startedNew = false;
	/** Cloud places File > Open offers next to "This device" (`fileProviders`). */
	fileProviders: readonly CloudFileProvider[] = [];
	imageProvider: ImageProvider | undefined;
	private readonly calculationProviders: CalcExternalProviders = {
		image: {
			resolve: (request) =>
				this.imageProvider ? this.imageProvider.resolve(request) : cellError('#BLOCKED!'),
			getImage: (source) => this.imageProvider?.getImage?.(source),
		},
	};
	/** The validation failure of the cell edit in progress; cleared once the draft changes or ends. */
	editError: { message: string; text: string } | null = null;
	readonly selection: SelectionModel = createSelectionModel();
	readonly commands: CommandRegistry;
	readonly dialogs: DialogRegistry;
	readonly dirty: DirtyState;
	readonly ctx: EditorContext;
	/** Co-editing over `ooxml-core/collab`; undo and redo go through it while shared. */
	readonly collab: XlsxCollaboration;
	/** Shows what others store while the workbook is open (`DocumentStorage.live`). */
	readonly live = new XlsxLiveChanges(this);
	/** Whether the version of the file being shown has unsaved edits. */
	#versionDirty: boolean | undefined;
	/** Builds the formula graph in idle time after a workbook opens. */
	readonly calcPreparation: CalcPreparation;
	/** Continues a recalculation that outlasted the edit that started it. */
	readonly calcSlices: CalcSlices;
	/** The `googleFonts` webfont fallback (off unless the host sets it). */
	readonly webfonts: XlsxWebfonts;
	limits: XlsxLoadLimits | undefined;
	/** The host's `fonts`: font files registered before a loaded workbook is first shown. */
	readonly hostFonts: XlsxHostFonts;
	private gridController: GridController | undefined;
	private readonly modelListeners = new Set<(change: unknown) => void>();
	private stopSession: (() => void) | undefined;
	private renderQueued = false;
	private lastSelection = '';
	private selectionSheet: Worksheet | undefined;
	private selectionAddress = '';
	/** View > Window: the windows once there are several (windows/controller.ts, loaded on use). */
	windows: WorkbookWindows | undefined;
	/** The views of the window in use; undefined for the first one, whose views the workbook holds. */
	private windowViews: WindowViews | undefined;
	private sheetSelections = new SheetSelections();
	/** The worksheet object on screen, to notice sheets inserted, moved or deleted around it. */
	private shownSheet: Worksheet | undefined;
	private moduleSheets: Worksheet[] = [];
	readonly calculated = new CalculatedSheets();
	/** A macro is changing the sheets, and goes on after it. */
	#macroSheets = false;

	/** Automatic or manual calculation: the workbook's own mode (`calcPr calcMode`). */
	get calculation(): CalculationMode {
		return this.workbook?.calcMode === 'manual' ? 'manual' : 'automatic';
	}

	constructor(readonly host: HTMLElement) {
		this.vba = new ProductVba(host, () =>
			host.shadowRoot && this.vbaNotices && this.workbook
				? {
						product: 'excel',
						appName: 'Microsoft Excel',
						dialogs: host.shadowRoot,
						notices: this.vbaNotices,
						fileName: () => this.fileName,
						locale: () => this.locale,
						readOnly: () => this.readOnly || !!this.collab.wanted,
						activeContent: () => this.customizationInput?.activeContent,
						others: () => this.linkedMacros?.whenIdle(),
						officeHost: async (signal, basic) =>
							(await import('./vba-host')).workbookVbaHost(this, signal, basic),
						documentModules: () =>
							this.workbook ? workbookModulePlan(this.workbook) : ['ThisWorkbook'],
						worksheetModules: () => (this.workbook ? worksheetModulePlan(this.workbook) : []),
						onWorksheetModules: (names, detached, missing, originals) => {
							if (this.workbook)
								bindWorksheetModules(this.workbook, names, detached, missing, originals);
						},
						onProjectCreated: () => {
							if (this.session) this.session.bindNewVbaProject();
							else if (this.workbook) workbookModulePlan(this.workbook, true);
						},
						prepareModuleRename: (module, name, procedures) =>
							this.session?.prepareButtonMacroRename(module, name, procedures),
						onChange: () => {
							this.revision++;
							this.dirty.set(true);
							this.requestRender();
							if (this.workbook) emit(host, 'workbook-change', { workbook: this.workbook });
						},
						onNotice: (message) => this.shell?.toast(message, 'warning'),
					}
				: null,
		);
		this.vba.released = () => {
			this.linkedMacros?.dispose();
			this.linkedMacros = undefined;
			this.vbaApplication = { enableEvents: true };
		};
		this.dirty = new DirtyState((dirty) => {
			emit(host, 'dirty-change', { dirty });
			this.requestRender();
		});
		const report = (what: string, error: unknown) => {
			const message = error instanceof Error ? error.message : String(error);
			this.shell?.toast(
				this.ctx.t('{what} failed: {message}', {
					what: this.ctx.t(what),
					message: this.ctx.t(message),
				}),
				'error',
			);
			const failure = error instanceof Error ? error : new Error(message);
			emit(host, 'workbook-error', { error: failure, message });
		};
		this.commands = createCommandRegistry(() => this.ctx, {
			onError: (id, error) => report(this.commands.get(id)?.label ?? id, error),
			isHidden: (id) => this.isHidden(id),
		});
		this.dialogs = createDialogRegistry(
			() => this.ctx,
			(name, error) => report(name, error),
		);
		this.selection.onChange((selection) => {
			if (selection.sheet === this.activeSheet)
				this.sheetSelections.remember(this.shownSheet, selection);
			const detail = {
				sheet: selection.sheet,
				ref: selectionRef(selection),
				active: activeRef(selection),
			};
			const sheet = this.workbook?.sheets[selection.sheet];
			if (
				sheet &&
				sheet === this.selectionSheet &&
				!selection.drawing &&
				selection.sheet === this.activeSheet &&
				this.selectionAddress !== detail.ref
			)
				this.vba.worksheetEvent({ kind: 'SelectionChange', sheet, areas: selection.ranges });
			this.selectionSheet = sheet;
			this.selectionAddress = detail.ref;
			this.ctx.emit('selection-change', detail);
			this.requestRender();
		});
		this.ctx = this.createContext();
		auditState(this.ctx).rules = savedErrorRules();
		provideCustomization(this.ctx, () => this.customization);
		attachCopyGate(host, this.ctx);
		provideContextMenuHost(this.ctx, {
			handler: () => this.surfaceActions.onContextMenu,
			itemsHook: () => this.surfaceActions.onContextMenuItems,
			available: (name) => workflowAvailable(this, name),
			delegate: (name) => openWorkflow(this, name),
		});
		editBridge(this.ctx).onChange(() => {
			const draft = editBridge(this.ctx).state();
			if (this.editError && (!draft.editing || draft.text !== this.editError.text))
				this.editError = null;
			this.host.dispatchEvent(new CustomEvent('editor-state-change'));
		});
		this.collab = collaborationFor(this);
		this.calcPreparation = new CalcPreparation(host, () => !!this.gridController?.isEditing());
		this.calcSlices = new CalcSlices({
			session: () => this.session,
			repaint: () => this.notifyModel({ kind: 'calculation' }),
			hidden: () => host.ownerDocument.hidden,
		});
		this.webfonts = new XlsxWebfonts({
			host,
			workbook: () => this.workbook,
			remeasure: () => this.gridController?.remeasure?.(),
		});
		this.hostFonts = new XlsxHostFonts({ host, relayout: () => this.webfonts.schedule() });
	}

	private createContext(): EditorContext {
		const core = this;
		return {
			host: core.host,
			get root() {
				return core.host.shadowRoot!;
			},
			session: () => core.session,
			macroShortcut: (key) =>
				canEditNow(core) && !core.collab.wanted ? core.vba.macroShortcut(key) : undefined,
			buttonMacros: () =>
				canEditNow(core) && !core.collab.wanted ? core.vba.buttonMacros() : undefined,
			hasVbaEdits: () => core.vba.hasProjectChanges,
			runAssignedMacro: (name) => {
				const book = core.workbook;
				const sheet = core.activeSheet;
				if (!canEditNow(core) || core.collab.wanted || !commitPending(core)) return false;
				return (
					book === core.workbook &&
					sheet === core.activeSheet &&
					canEditNow(core) &&
					!core.collab.wanted &&
					core.vba.runAssignedMacro(name)
				);
			},
			askMacros: (kind, areas) => {
				const sheet = core.workbook?.sheets[core.activeSheet];
				return sheet && canEditNow(core) && !core.collab.wanted
					? core.vba.askWorksheet({ kind, sheet, areas })
					: undefined;
			},
			linkedMacro: (macro) => linkedMacroRun(core, macro),
			linkedMacrosAllowed: () => linkedMacrosAllowed(core),
			workbook: () => core.workbook,
			activeSheet: () => core.activeSheet,
			setActiveSheet: (index) => core.setActiveSheet(index),
			windowViews: () => core.windowViews,
			selection: core.selection,
			readOnly: () => core.readOnly,
			t: translator(() => core.locale),
			commands: core.commands,
			dialogs: core.dialogs,
			grid: () => core.gridController,
			attachGrid: (grid) => {
				core.gridController = grid;
				core.requestRender();
			},
			onModelChange: (listener) => {
				core.modelListeners.add(listener);
				return () => {
					core.modelListeners.delete(listener);
				};
			},
			requestRender: () => core.requestRender(),
			toast: (message, kind) => core.shell?.toast(message, kind),
			emit: (type, detail) => {
				// The grid and the selection model may both report one move; announce it once.
				if (type === 'selection-change') {
					const key = JSON.stringify(detail);
					if (key === core.lastSelection) return true;
					core.lastSelection = key;
				}
				if (type === 'validation-error') {
					const message = (detail as { message?: unknown }).message;
					core.editError = {
						message: typeof message === 'string' ? message : '',
						text: editBridge(core.ctx).state().text,
					};
					core.requestRender();
				}
				return emitEvent(core.host, type, detail);
			},
			authorName: () => core.authorName,
			validateReplace: () => core.validateReplace,
			dataSources: () => core.customizationInput?.dataSources,
			locale: () => core.locale,
			collaborationActive: () => core.collab.active,
			canGroupShared: (sheet, drawings) => core.collab.canGroup(sheet, drawings),
			history: () => core.collab.history() ?? core.session,
			isCollaborating: () => core.collab.busy,
			remoteSelections: () => core.collab.remoteSelections(),
			onRemoteSelectionsChange: (listener) => core.collab.onRemoteChange(listener),
		};
	}

	/** Debounced refresh of the ribbon, title bar and status bar. */
	requestRender(): void {
		if (this.renderQueued) return;
		this.renderQueued = true;
		queueMicrotask(() => {
			this.renderQueued = false;
			this.live.sync();
			this.shell?.render();
			this.#reportZoom();
			this.host.dispatchEvent(new CustomEvent('editor-state-change'));
		});
	}

	/** The zoom of the shown sheet, in percent: the grid's own when it is mounted. */
	get zoom(): number {
		return this.gridController?.zoom() ?? activeView(this.ctx)?.zoom ?? 100;
	}

	/** Announces `zoom-change` once per change of the shown zoom (a zoom command, a sheet switch, a load). */
	#reportZoom(): void {
		if (!this.workbook) return;
		const zoom = this.zoom;
		if (zoom === this.#reportedZoom) return;
		this.#reportedZoom = zoom;
		emit(this.host, 'zoom-change', { zoom, sheet: this.activeSheet });
	}

	notifyModel(change: unknown): void {
		for (const listener of [...this.modelListeners]) {
			try {
				listener(change);
			} catch (error) {
				console.error(error);
			}
		}
		try {
			this.gridController?.invalidate();
		} catch {
			// A failing repaint must not break the edit that triggered it.
		}
		this.requestRender();
	}

	/**
	 * Replaces the workbook (load, new, template, property), with a fresh edit session. The
	 * calculation the workbook asks for on open runs first, unless the caller already ran it
	 * (`calculate` false: a file opened through the workbook worker). With `sameFile` the workbook is
	 * an edited copy of the open one: what belongs to the file stays, it has unsaved changes, and the
	 * grid keeps its scroll position.
	 */
	setWorkbook(
		workbook: Workbook | undefined,
		{ calculate = true, sameFile = false }: { calculate?: boolean; sameFile?: boolean } = {},
	): boolean {
		this.vba.document();
		this.loading = false;
		if (!sameFile) this.recovery?.reset();
		// The room is bound to the old edit session: leave it, and rejoin below only when the host
		// asked for sharing declaratively (the `collaboration` property).
		if (this.collab.suspend() && !this.collab.wanted)
			this.shell?.toast(this.ctx.t('Sharing stopped because another workbook was opened.'));
		if (!sameFile) {
			this.fileGeneration++;
			this.savePassword = undefined;
			this.openedEncrypted = false;
			this.fileStorage = undefined;
			this.live.isPicked = false;
			this.setFileReadOnly(false);
			clearSaveNotice(this.vbaNotices);
		}
		this.stopSession?.();
		this.stopSession = undefined;
		this.calcSlices.stop();
		this.windows?.destroy();
		this.windows = undefined;
		this.useViews(undefined);
		this.workbook = workbook;
		const pending =
			workbook && calculate && needsCalculationOnOpen(workbook)
				? prepareWorkbookFormulas(workbook)
				: undefined;
		let calculationStopped = false;
		if (workbook && calculate && !pending)
			calculationStopped = this.calculateInitialWorkbook(workbook);
		this.session = workbook ? this.createSession(workbook) : undefined;
		this.stopSession = this.session?.onChange((change) => this.onSessionChange(change));
		this.calcPreparation.start(pending ? undefined : this.session);
		if (pending && workbook) {
			const session = this.session;
			void pending.then(() => {
				if (this.workbook !== workbook || this.session !== session) return;
				if (this.dirty.dirty && session) session.calculateNow({ full: true });
				else this.calculateInitialWorkbook(workbook);
				this.calcPreparation.start(session);
				this.notifyModel({ kind: 'load' });
			});
		}
		const sheets = workbook?.sheets.length ?? 0;
		const preferred = workbook?.activeSheet ?? 0;
		this.activeSheet = Math.min(Math.max(0, preferred), Math.max(0, sheets - 1));
		if (workbook?.sheets[this.activeSheet]?.state !== 'visible') {
			const visible = workbook?.sheets.findIndex((sheet) => sheet.state === 'visible') ?? -1;
			if (visible >= 0) this.activeSheet = visible;
		}
		this.lastSelection = '';
		this.selectionSheet = undefined;
		this.shownSheet = workbook?.sheets[this.activeSheet];
		this.moduleSheets = workbook?.sheets.slice() ?? [];
		this.calculated.mark(this.session);
		const project = workbookVbaSource(workbook);
		if (project) this.vba.document(project, true);
		this.selection.set(initialSelection(this.activeSheet, workbook));
		// Restoring the same A1 selection as the previous workbook is silent.
		this.selectionSheet = this.shownSheet;
		this.selectionAddress = selectionRef(this.selection.get());
		if (sameFile) this.revision++;
		this.dirty.set(this.#versionDirty ?? sameFile);
		this.notifyModel({ kind: 'load', keepScroll: sameFile });
		this.webfonts.shown(workbook);
		this.collab.resume();
		return calculationStopped;
	}

	/** Calculates a freshly opened workbook; true when the time or work limit stopped it. */
	private calculateInitialWorkbook(workbook: Workbook): boolean {
		try {
			const result = calculateOnOpen(
				workbook,
				this.imageProvider
					? {
							providers: this.calculationProviders,
							timeLimitMs: DEFAULT_OPEN_LIMITS.pageMs,
							workCap: DEFAULT_OPEN_LIMITS.pageWorkCap,
						}
					: {},
			);
			return result.stopped !== undefined;
		} catch (error) {
			console.error(error);
			return false;
		}
	}

	private createSession(workbook: Workbook): EditSession | undefined {
		try {
			return createEditSession(workbook, {
				defaultSheetBase: sheetBaseName(this.ctx.t),
				autoRowHeight: true,
				calculationSlice: FIRST_SLICE_MS,
				calcOptions: { providers: this.calculationProviders },
				measureText: (text, font) => this.measureText(text, font),
			});
		} catch (error) {
			// A model the session cannot drive (for example a partial object) is shown read-only.
			console.warn('xlsx-editor: the workbook could not be opened for editing', error);
			return undefined;
		}
	}

	private onSessionChange(change: WorkbookChange): void {
		this.calcSlices.schedule();
		if (change.viewOnly) {
			this.notifyModel(change);
			return;
		}
		if (change.settledCalculation) {
			// The results of edits already counted: the host hears of them, the save state does not.
			this.#raiseCalculate(true);
			if (this.workbook) emit(this.host, 'workbook-change', { workbook: this.workbook });
			this.notifyModel({ kind: 'calculation' });
			return;
		}
		const workbook = this.workbook;
		// VBA can rename a tab or change its visibility mid-procedure. Rebinding
		// the same objects here would terminate the running procedure.
		if (
			workbook &&
			(change.kind === 'remote' ||
				change.kind === 'undo' ||
				change.kind === 'redo' ||
				((change.kind === 'sheets' || change.structural) &&
					(this.moduleSheets.length !== workbook.sheets.length ||
						this.moduleSheets.some((sheet, i) => sheet !== workbook.sheets[i]))))
		) {
			const known = this.moduleSheets;
			this.moduleSheets = workbook.sheets.slice();
			this.vba.syncWorksheets(this.#macroSheets);
			if (
				(change.kind === 'sheets' || change.kind === 'batch') &&
				!change.external &&
				!SHEET_COPIES.includes(change.label)
			)
				for (const sheet of workbook.sheets)
					if (!known.includes(sheet)) this.vba.worksheetEvent({ kind: 'NewSheet', sheet });
		}
		if (workbook) this.followShownSheet(workbook);
		this.windows?.keepActiveSheet();
		if (workbook && !change.external && !change.deferredCalculation) {
			this.calculated.note(this.session, !!change.valuesKept);
			this.#raiseCalculate(
				change.kind !== 'sheets' && (change.kind !== 'batch' || !!change.batchCells?.length),
			);
			if (change.kind === 'batch') {
				for (const target of change.batchCells ?? []) {
					const sheet = workbook.sheets[target.sheet];
					if (sheet) this.vba.worksheetEvent({ kind: 'Change', sheet, areas: target.ranges });
				}
			} else if (change.kind === 'cells' && change.sheet !== undefined && change.ranges?.length) {
				const sheet = workbook.sheets[change.sheet];
				if (sheet) this.vba.worksheetEvent({ kind: 'Change', sheet, areas: change.ranges });
			}
		}
		this.revision++;
		this.dirty.set(this.#versionDirty ?? true);
		if (workbook) emit(this.host, 'workbook-change', { workbook });
		this.notifyModel(change);
		if (workbook) this.webfonts.refresh(workbook);
	}

	/** Excel computes before it raises Change. A macro's own edits raise theirs with its next line. */
	#raiseCalculate(moved: boolean): void {
		if (this.vba.accepts('Calculate')) {
			for (const sheet of this.calculated.take(this.session, moved))
				this.vba.worksheetEvent({ kind: 'Calculate', sheet });
		} else if (!this.vba.busy) this.calculated.mark(this.session);
	}

	/** Runs a macro's edit of the sheets: its project takes them up once the macro has ended. */
	macroSheets<T>(edit: () => T): T {
		this.#macroSheets = true;
		try {
			return edit();
		} finally {
			this.#macroSheets = false;
		}
	}

	/** Shows a version of the open file with `show`; the workbook then is unsaved as told. */
	takeVersion(isDirty: boolean, show: () => void): void {
		this.#versionDirty = isDirty;
		try {
			show();
		} finally {
			this.#versionDirty = undefined;
		}
		this.dirty.set(isDirty);
	}

	/** Others moved cells of `sheets`: the selections go with them, which is no SelectionChange. */
	followCells(
		sheets: readonly Worksheet[],
		move: (selection: Selection, sheet: Worksheet) => Selection,
	): void {
		for (const sheet of sheets)
			this.sheetSelections.follow(sheet, (selection) => move(selection, sheet));
		for (const { place } of this.windows?.list ?? [])
			if (place.sheet && place.selection)
				Object.assign(place, { selection: move(place.selection, place.sheet) });
		const { shownSheet } = this;
		if (!shownSheet) return;
		this.selectionSheet = undefined;
		this.selection.set(move(this.selection.get(), shownSheet));
		this.selectionSheet = shownSheet;
		this.selectionAddress = selectionRef(this.selection.get());
	}

	setActiveSheet(index: number, force = false): void {
		const sheet = this.workbook?.sheets[index];
		if (!sheet || (index === this.activeSheet && !force)) return;
		if (this.gridController?.isEditing() && !this.gridController.commitEdit()) return;
		const previous = this.shownSheet;
		this.activeSheet = index;
		if (this.workbook && !this.windowViews) this.workbook.activeSheet = index;
		this.shownSheet = sheet;
		this.selection.set(this.sheetSelections.restore(index, this.workbook));
		if (previous !== sheet) {
			if (previous) this.vba.worksheetEvent({ kind: 'Deactivate', sheet: previous });
			this.vba.worksheetEvent({ kind: 'Activate', sheet });
		}
		emit(this.host, 'sheet-change', { index, name: sheet.name });
		this.notifyModel({ kind: 'sheet', sheet: index });
	}

	/** Reads and writes selections in the views of the window in use. */
	private useViews(views: WindowViews | undefined): void {
		this.windowViews = views;
		this.sheetSelections = new SheetSelections(views ? (sheet) => views.viewOf(sheet) : undefined);
	}

	/** Moves the editor to another window on the workbook, at the sheet and cells it stood on. */
	enterWindow(views: WindowViews | undefined, place: WindowPlace): void {
		const { workbook } = this;
		if (!workbook) return;
		this.useViews(views);
		const index = shownSheetIndex(workbook.sheets, place.sheet);
		const sheet = workbook.sheets[index];
		const moved = index !== this.activeSheet;
		this.activeSheet = index;
		this.shownSheet = sheet;
		if (!views) workbook.activeSheet = index;
		// Changing window is no SelectionChange of the worksheet.
		this.selectionSheet = undefined;
		const { active, anchor, ranges } =
			(sheet === place.sheet && place.selection) || this.sheetSelections.restore(index, workbook);
		this.selection.set({ sheet: index, active, anchor, ranges });
		if (moved && sheet) emit(this.host, 'sheet-change', { index, name: sheet.name });
		this.notifyModel({ kind: 'window', place });
	}

	/**
	 * After an edit that inserted, moved or deleted sheets: keep showing the same worksheet at its
	 * new index, or, when it was deleted, switch to the nearest visible sheet (always announcing
	 * `sheet-change` and restoring that sheet's selection, even when the index is unchanged).
	 */
	private followShownSheet(workbook: Workbook): void {
		const shown = this.shownSheet;
		if (workbook.sheets[this.activeSheet] === shown && shown) return;
		const moved = shown ? workbook.sheets.indexOf(shown) : -1;
		if (moved >= 0 && shown) {
			this.activeSheet = moved;
			if (!this.windowViews) workbook.activeSheet = moved;
			this.selection.set({ ...this.selection.get(), sheet: moved });
			emit(this.host, 'sheet-change', { index: moved, name: shown.name });
			return;
		}
		const sheets = workbook.sheets;
		const from = Math.min(this.activeSheet, Math.max(0, sheets.length - 1));
		const after = sheets.findIndex((sheet, i) => i >= from && sheet.state === 'visible');
		const any = sheets.findIndex((sheet) => sheet.state === 'visible');
		const next = after >= 0 ? after : any >= 0 ? any : 0;
		if (sheets[next]) this.setActiveSheet(next, true);
		else this.shownSheet = undefined;
	}

	/** Text width for the core's automatic row heights, from the grid's canvas measurer. */
	private measureText(text: string, font: FontView): number {
		const grid = this.gridController;
		if (!grid) return approximateMeasure(text, font);
		const css = `${font.italic ? 'italic ' : ''}${font.bold ? 'bold ' : ''}${font.sizePx}px ${workbookFontFamily(font.family)}`;
		return grid.measureText(text, css);
	}

	/** Iterative calculation as the workbook stores it (`calcPr iterate`); undefined when off. */
	get iteration(): { count: number; delta: number } | undefined {
		const iterate = this.workbook?.iterate;
		return iterate ? { count: iterate.count, delta: iterate.delta } : undefined;
	}

	/**
	 * Turns iterative calculation on (with its maximum iterations and maximum change) or off
	 * (`undefined`) and recalculates, so circular references settle or are reported again. The core
	 * session has no undoable setter for this yet, so it is not an undo step; it marks the workbook
	 * as changed so it is saved.
	 */
	setIterativeCalculation(next: { count: number; delta: number } | undefined): void {
		const workbook = this.workbook;
		if (!workbook || this.readOnly) return;
		const clean = next
			? {
					count: Math.min(32767, Math.max(1, Math.round(Number(next.count)) || 100)),
					delta:
						Number.isFinite(Number(next.delta)) && Number(next.delta) >= 0
							? Number(next.delta)
							: 0.001,
				}
			: undefined;
		const current = workbook.iterate;
		if (clean?.count === current?.count && clean?.delta === current?.delta) return;
		this.session?.calculation?.finish();
		if (clean) workbook.iterate = clean;
		else delete workbook.iterate;
		this.session?.calculateNow();
		this.revision++;
		this.dirty.set(true);
		this.notifyModel({ kind: 'calculation' });
	}

	/** Switches automatic or manual calculation on the live session (one undo step, saved). */
	setCalculation(mode: CalculationMode): void {
		if (mode === this.calculation) return;
		this.session?.setCalcMode(mode === 'manual' ? 'manual' : 'auto');
	}

	setLocale(value: string): void {
		const next = normalizeEditorLocale(value);
		if (next === this.locale) return;
		this.locale = next;
		this.relocalize();
		if (next === 'en' || STRINGS[next] !== STRINGS.en) return;
		void loadEditorStrings(next).then(
			() => {
				if (this.locale === next) this.relocalize();
			},
			() => {},
		);
	}

	private relocalize(): void {
		this.shell?.relocalize();
		this.notifyModel({ kind: 'locale' });
	}

	/** True for a command the host hid: `hiddenActions`, or a disabled capability's. */
	isHidden(id: string): boolean {
		return (
			this.hiddenActions.includes(id) ||
			this.customization.commands.has(id) ||
			this.customization.hiddenHelp.has(id)
		);
	}

	/** Replaces the customisation; false when it is the same object. */
	setCustomization(value: ExcelCustomization | null): boolean {
		if (value === this.customizationInput) return false;
		const external = this.customization.allowExternalContent;
		const active = resolveActiveContent(this.customizationInput?.activeContent);
		this.customizationInput = value;
		this.customization = resolveExcelCustomization(value);
		if (
			external !== this.customization.allowExternalContent ||
			active.linkedMacros !== resolveActiveContent(value?.activeContent).linkedMacros
		)
			this.gridController?.invalidate();
		// `capabilities.edit` is a lock of its own: the host's switch is left as it was.
		this.#applyReadOnly();
		this.requestRender();
		return true;
	}

	/** The host's switch, as the host set it (the `read-only` attribute reflects it). */
	get hostReadOnly(): boolean {
		return this.#hostReadOnly;
	}

	/** The host's switch. Turning it off never lifts a `viewer` role or `capabilities.edit`. */
	setReadOnly(readOnly: boolean): boolean {
		this.#hostReadOnly = readOnly;
		return this.#applyReadOnly();
	}

	/** Set while the open file is read-only (a cloud file the user cannot edit); the stricter wins. */
	get isFileReadOnly(): boolean {
		return this.#fileReadOnly;
	}

	setFileReadOnly(locked: boolean): boolean {
		this.#fileReadOnly = locked;
		return this.#applyReadOnly();
	}

	/** Set by sharing while the role is `viewer`; independent of the host's switch. */
	setRoleReadOnly(locked: boolean): boolean {
		this.#roleReadOnly = locked;
		return this.#applyReadOnly();
	}

	#applyReadOnly(): boolean {
		const readOnly =
			this.#hostReadOnly || this.#roleReadOnly || this.#fileReadOnly || !this.customization.canEdit;
		const changed = readOnly !== this.readOnly;
		// A host change under a role lock leaves the effective value alone but is still reported,
		// so a controlled parent only ever mirrors `hostReadOnly`.
		if (!changed && this.#hostReadOnly === this.#reportedHost) return false;
		this.#reportedHost = this.#hostReadOnly;
		this.readOnly = readOnly;
		if (changed) {
			if (readOnly && this.gridController?.isEditing()) this.gridController.cancelEdit();
			this.notifyModel({ kind: 'readonly', readOnly });
		}
		emit(this.host, 'readonly-change', {
			readOnly,
			locked: this.#roleReadOnly,
			hostReadOnly: this.#hostReadOnly,
		});
		if (changed)
			emit(this.host, 'mode-change', {
				mode: readOnly ? 'view' : 'edit',
				locked: this.#roleReadOnly,
			});
		return changed;
	}
}
