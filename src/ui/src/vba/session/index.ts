import {
	createVbaProjectModel,
	highlightVbaCode,
	readVbaProject,
	saveVbaProject,
	splitVbaModuleSource,
	type ReadVbaProjectOptions,
	type SaveVbaProjectResult,
	type VbaHostProduct,
	type VbaProjectModel,
	type VbaProjectRead,
} from 'ooxml-core/vba';
import type { VbaOfficeHost, VbaRunResult, VbaWorkerChannel } from 'ooxml-core/vba/run';
import { alertDialog, confirmDialog } from '../../controls';
import {
	isVbaMacroName,
	registerVbaElements,
	VBA_EDITOR_EVENTS,
	VBA_MACROS_EVENTS,
	VBA_TRUST_EVENTS,
	vbaTranslator,
	vbaUiStrings,
	type OfficeUiVbaEditor,
	type OfficeUiVbaMacrosDialog,
	type OfficeUiVbaTrustBar,
	type VbaMacrosEventDetail,
} from '../index';
import { appendSub, removeSub } from './edits';
import { openActions, trustModelOf } from './policy';
import { VbaRunBridge } from './run';
import {
	editorDiagnostics,
	editorProject,
	headerLines,
	macrosModel,
	type VbaDiagnosticsByModule,
	type VbaSessionAbility,
} from './views';

export interface VbaDocumentSessionOptions {
	readonly product: VbaHostProduct;
	readonly appName: string;
	readonly dialogs: HTMLElement | ShadowRoot;
	readonly notices: HTMLElement;
	readonly fileName: () => string;
	readonly locale: () => string;
	readonly readOnly: () => boolean;
	readonly onChange: () => void;
	readonly onNotice: (text: string) => void;
	readonly documentModules?: () => readonly string[];
	readonly startWorker?: () => VbaWorkerChannel | Promise<VbaWorkerChannel>;
	readonly officeHost?: () => VbaOfficeHost | Promise<VbaOfficeHost>;
}

/** Owns VBA edits and consent for exactly one open document. */
export class VbaDocumentSession {
	readonly #runner: VbaRunBridge;
	readonly #events = new AbortController();
	#read: VbaProjectRead = { status: 'none' };
	#enabled = false;
	#disposed = false;
	#busy = false;
	#opening = false;
	#allowMacroSave = false;
	#revision = 0;
	#diagnostics: VbaDiagnosticsByModule = new Map();
	readonly #trustBars = new Map<HTMLElement, OfficeUiVbaTrustBar>();
	#macros?: OfficeUiVbaMacrosDialog;
	#editor?: OfficeUiVbaEditor;

	constructor(private readonly options: VbaDocumentSessionOptions) {
		registerVbaElements(options.dialogs.ownerDocument.defaultView?.customElements);
		this.#runner = new VbaRunBridge({
			product: options.product,
			appName: options.appName,
			dialogHost: () => options.dialogs,
			locale: options.locale,
			debug: (text) => this.#editor?.appendImmediate(text),
			...(options.startWorker ? { start: options.startWorker } : {}),
			...(options.officeHost ? { officeHost: options.officeHost } : {}),
		});
	}

	load(bytes: Uint8Array | ArrayBuffer, options?: ReadVbaProjectOptions): Promise<void> {
		return this.loadResult(() => readVbaProject(bytes, options));
	}

	async loadResult(readProject: () => Promise<VbaProjectRead>): Promise<void> {
		this.#opening = true;
		this.#enabled = false;
		this.#allowMacroSave = false;
		this.#read = { status: 'none' };
		this.#clearTrust();
		this.#runner.dispose();
		const revision = ++this.#revision;
		try {
			const read = await readProject();
			if (this.#disposed || revision !== this.#revision) return;
			if (read.status === 'ok' && read.project.host !== this.options.product) return;
			this.#read = read;
			this.#showTrust();
		} finally {
			if (revision === this.#revision) {
				this.#opening = false;
				this.refresh();
			}
		}
	}

	get #project(): VbaProjectModel | null {
		return this.#read.status === 'ok' ? this.#read.project : null;
	}

	get hasProjectChanges(): boolean {
		return this.#project?.changed === true;
	}

	/** The format loader rejected the project's package relationships. */
	block(): void {
		this.#enabled = false;
		this.#runner.dispose();
		this.#read = { status: 'untrusted', suspicion: [], message: this.#t('projectUntrusted') };
		this.#showTrust();
		this.refresh();
	}

	get #t() {
		return vbaTranslator(vbaUiStrings(this.options.locale()));
	}

	get #ability(): VbaSessionAbility {
		const project = this.#project;
		const denied =
			this.#read.status === 'untrusted'
				? this.#t('projectUntrusted')
				: this.#read.status === 'unreadable'
					? this.#t('projectUnreadable')
					: null;
		return {
			canRun: !!project && this.#enabled && !this.#busy,
			canEdit:
				!denied && !project?.locked && !this.options.readOnly() && !this.#busy && !this.#opening,
			...(!this.#enabled
				? { runReason: denied ?? this.#t(project ? 'enableToRun' : 'macrosDisabled') }
				: {}),
			...(project?.locked
				? { editReason: this.#t('projectLocked') }
				: denied
					? { editReason: denied }
					: {}),
		};
	}

	#clearTrust(): void {
		for (const bar of this.#trustBars.values()) bar.remove();
		this.#trustBars.clear();
	}

	#showTrust(): void {
		this.#showTrustIn(this.options.notices);
		if (this.#editor?.isConnected) this.#showTrustIn(this.#editor);
		if (this.#macros?.open) this.#showTrustIn(this.#macros);
	}

	#showTrustIn(host: HTMLElement): OfficeUiVbaTrustBar | undefined {
		if (this.#enabled) return;
		const model = trustModelOf(this.#read, this.options.product, this.#t);
		if (!model) return;
		const bar = this.#trustBars.get(host) ?? this.#createTrustBar(host);
		this.#trustBars.set(host, bar);
		bar.model = model;
		bar.locale = this.options.locale();
		if (bar.parentElement !== host) host.append(bar);
		return bar;
	}

	#createTrustBar(host: HTMLElement): OfficeUiVbaTrustBar {
		const bar = this.options.notices.ownerDocument.createElement(
			'office-ui-vba-trust-bar',
		) as OfficeUiVbaTrustBar;
		if (host !== this.options.notices) bar.slot = 'macro-trust';
		const signal = this.#events.signal;
		const restoreFocus = () => {
			if (host === this.#editor) this.#editor.codePane?.focusCode();
			if (host === this.#macros) this.#macros.focusName();
		};
		bar.addEventListener(
			VBA_TRUST_EVENTS.enable,
			() => {
				const project = this.#project;
				if (
					!project ||
					this.#enabled ||
					this.#disposed ||
					!bar.isConnected ||
					this.#trustBars.get(host) !== bar ||
					(host === this.#macros && !this.#macros.open)
				)
					return;
				const revision = this.#revision;
				this.#enabled = true;
				this.#clearTrust();
				this.refresh();
				restoreFocus();
				const actions = openActions(this.options.product, project);
				if (!actions.length) return;
				void this.#execute(async () => {
					for (const action of actions) {
						if (this.#disposed || revision !== this.#revision) return;
						const result =
							action.kind === 'event'
								? await this.#runner.fireEvent(action.module, action.event)
								: await this.#runner.run(action.name);
						if (!result.ok) return result;
					}
				});
			},
			{ signal },
		);
		bar.addEventListener(
			VBA_TRUST_EVENTS.dismiss,
			() => {
				bar.remove();
				restoreFocus();
			},
			{ signal },
		);
		return bar;
	}

	openMacros(): void {
		if (this.#disposed) return;
		this.#macros ??= this.#createMacros();
		this.refresh();
		if (!this.#macros.isConnected) this.options.dialogs.append(this.#macros);
		this.#macros.open = true;
		this.#showTrustIn(this.#macros);
	}

	#createMacros(): OfficeUiVbaMacrosDialog {
		const dialog = this.options.dialogs.ownerDocument.createElement(
			'office-ui-vba-macros-dialog',
		) as OfficeUiVbaMacrosDialog;
		const signal = this.#events.signal;
		const detail = (event: Event) => (event as CustomEvent<VbaMacrosEventDetail>).detail;
		dialog.addEventListener(
			VBA_MACROS_EVENTS.run,
			(event) => {
				const macro = detail(event).macro;
				if (macro) void this.#execute(() => this.#runner.run(macro.qualifiedName));
			},
			{ signal },
		);
		dialog.addEventListener(
			VBA_MACROS_EVENTS.edit,
			(event) => {
				const macro = detail(event).macro;
				if (!macro) return;
				const entry = this.#project
					?.macros()
					.find((item) => item.qualifiedName === macro.qualifiedName);
				if (entry)
					this.openEditor(entry.module, this.#procedureLine(entry.module, entry.procedure));
			},
			{ signal },
		);
		dialog.addEventListener(
			VBA_MACROS_EVENTS.create,
			(event) => {
				const name = detail(event).name;
				if (!isVbaMacroName(name)) return;
				this.#edit((project) => {
					const module =
						project.modules().find((item) => item.kind === 'standard' && !item.readOnly) ??
						project.addModule('standard');
					if (
						project
							.procedures(module.name)
							.some((item) => item.name.toLowerCase() === name.toLowerCase())
					)
						return;
					const added = appendSub(module.code, name);
					project.setModuleCode(module.name, added.code);
					this.openEditor(module.name, added.line);
				});
			},
			{ signal },
		);
		dialog.addEventListener(
			VBA_MACROS_EVENTS.delete,
			(event) => {
				const macro = detail(event).macro;
				const entry = this.#project
					?.macros()
					.find((item) => item.qualifiedName === macro?.qualifiedName);
				if (!entry) return;
				const line = this.#procedureLine(entry.module, entry.procedure);
				const module = this.#project?.modules().find((item) => item.name === entry.module);
				if (module && line)
					this.#edit((project) => project.setModuleCode(module.name, removeSub(module.code, line)));
			},
			{ signal },
		);
		return dialog;
	}

	#procedureLine(module: string, name: string): number | undefined {
		return this.#project?.procedures(module).find((item) => item.name === name)?.line;
	}

	openEditor(module?: string, line?: number): void {
		if (this.#disposed) return;
		this.#editor ??= this.#createEditor();
		this.refresh();
		if (!this.#editor.isConnected) this.options.dialogs.append(this.#editor);
		this.#showTrustIn(this.#editor);
		if (module) this.#editor.openModule(module, line);
	}

	#createEditor(): OfficeUiVbaEditor {
		const editor = this.options.dialogs.ownerDocument.createElement(
			'office-ui-vba-editor',
		) as OfficeUiVbaEditor;
		editor.modal = true;
		editor.highlighter = highlightVbaCode;
		const signal = this.#events.signal;
		const on = <T>(type: string, fn: (detail: T) => void): void => {
			editor.addEventListener(type, (event) => fn((event as CustomEvent<T>).detail), { signal });
		};
		on<{ module: string; source: string }>(VBA_EDITOR_EVENTS.sourceChange, ({ module, source }) =>
			this.#edit((project) => project.setModuleCode(module, source)),
		);
		on<{ kind: 'standard' | 'class' }>(VBA_EDITOR_EVENTS.insert, ({ kind }) =>
			this.#edit((project) => this.openEditor(project.addModule(kind).name)),
		);
		on<{ module: string }>(VBA_EDITOR_EVENTS.remove, ({ module }) =>
			this.#edit((project) => project.removeModule(module)),
		);
		on<{ module: string; name: string }>(VBA_EDITOR_EVENTS.rename, ({ module, name }) =>
			this.#edit((project) => {
				project.renameModule(module, name);
				this.openEditor(name);
			}),
		);
		on<{ module: string; procedure: string | null }>(
			VBA_EDITOR_EVENTS.run,
			({ module, procedure }) => {
				if (!this.#enabled && this.#project) {
					this.#showTrustIn(editor)?.focusConsent();
					return;
				}
				if (procedure) void this.#execute(() => this.#runner.run(`${module}.${procedure}`));
				else this.openMacros();
			},
		);
		on<{ text: string }>(
			VBA_EDITOR_EVENTS.immediate,
			({ text }) => void this.#execute(() => this.#runner.immediate(text)),
		);
		on(VBA_EDITOR_EVENTS.reset, () => {
			if (this.#busy) this.#runner.cancel();
			else if (this.#enabled)
				void this.#runner.reset().catch((error: unknown) => this.#notifyError(error));
		});
		on(VBA_EDITOR_EVENTS.close, () => editor.remove());
		return editor;
	}

	#edit(change: (project: VbaProjectModel) => void): void {
		if (!this.#ability.canEdit || this.#disposed) return;
		try {
			const previous = this.#project;
			const modules = this.options.documentModules?.();
			const project =
				previous ??
				createVbaProjectModel(this.options.product, modules ? { documentModules: modules } : {});
			this.#read = { status: 'ok', project };
			try {
				change(project);
			} catch (error) {
				if (!previous) this.#read = { status: 'none' };
				throw error;
			}
			this.#diagnostics = new Map();
			this.#revision++;
			this.#showTrust();
			this.options.onChange();
		} catch (error) {
			this.#notifyError(error);
		} finally {
			this.refresh();
		}
	}

	async #execute(work: () => Promise<VbaRunResult | undefined>): Promise<void> {
		const project = this.#project;
		if (!project || !this.#ability.canRun || this.#disposed) return;
		const revision = this.#revision;
		this.#busy = true;
		this.refresh();
		try {
			const loaded = await this.#runner.load(project, revision);
			if (this.#disposed || this.#revision !== revision) return;
			if (loaded) {
				const headers = new Map(
					project
						.runnableModules()
						.map((module) => [
							module.name.toLowerCase(),
							headerLines(splitVbaModuleSource(module.source).header),
						]),
				);
				this.#diagnostics = editorDiagnostics(
					loaded.diagnostics,
					(name) => headers.get(name.toLowerCase()) ?? 0,
				);
			}
			const result = await work();
			if (result && !result.ok && result.status !== 'cancel' && !this.#disposed) {
				const error = result.error;
				const description = error?.description ?? result.message ?? result.status;
				const message =
					result.status === 'compile'
						? this.#t('compileError', { description })
						: error
							? this.#t('runtimeError', { number: error.number, description })
							: this.#t('runStopped', { message: description });
				await alertDialog({ host: this.options.dialogs, title: this.#t('errorTitle'), message });
			}
		} catch (error) {
			this.#notifyError(error);
		} finally {
			this.#busy = false;
			this.refresh();
		}
	}

	#notifyError(error: unknown): void {
		if (!this.#disposed)
			this.options.onNotice(
				this.#t('editFailed', { message: error instanceof Error ? error.message : String(error) }),
			);
	}

	refresh(): void {
		const ability = this.#ability;
		const fileName = this.options.fileName();
		if (this.#macros) {
			this.#macros.locale = this.options.locale();
			this.#macros.model = macrosModel(this.#project, ability, fileName);
		}
		if (this.#editor) {
			this.#editor.locale = this.options.locale();
			this.#editor.project = editorProject(
				this.#project,
				this.options.product,
				ability,
				fileName,
				this.#t,
				this.#diagnostics,
			);
			this.#editor.running = this.#busy;
			this.#editor.note = this.options.officeHost ? '' : this.#t('sessionNote');
			this.#editor.immediateDisabledReason = ability.runReason ?? '';
		}
	}

	async save(
		bytes: Uint8Array,
		options?: ReadVbaProjectOptions,
		recovery = false,
	): Promise<SaveVbaProjectResult> {
		const project = this.#project;
		const unchanged = { bytes, changed: false, notices: [] };
		if (!project?.changed || this.#disposed) return unchanged;
		const revision = this.#revision;
		const saved = await saveVbaProject(bytes, project, options);
		if (this.#disposed || revision !== this.#revision)
			throw new Error('The VBA project changed while saving.');
		const extension = saved.extension;
		const formatChanged = saved.notices.some(({ code }) => code === 'made-macro-enabled');
		if (
			!recovery &&
			extension &&
			formatChanged &&
			!(await this.#confirmMacroFormat(extension, revision))
		)
			return unchanged;
		for (const notice of saved.notices) {
			if (!recovery && notice.code === 'signatures-removed')
				this.options.onNotice(this.#t('noticeSignaturesRemoved'));
		}
		return saved;
	}

	/** The core presentation writer applies this project before any encryption. */
	async preparePresentationSave(macroEnabled: boolean, recovery: boolean) {
		const project = this.#project;
		if (!project?.changed || this.#disposed) return undefined;
		const revision = this.#revision;
		if (!macroEnabled && !recovery && !(await this.#confirmMacroFormat('pptm', revision)))
			return undefined;
		if (!recovery && project.signaturesWillBeRemoved)
			this.options.onNotice(this.#t('noticeSignaturesRemoved'));
		return project.toBytes();
	}

	async #confirmMacroFormat(extension: string, revision: number): Promise<boolean> {
		if (!this.#allowMacroSave) {
			const keep = await confirmDialog({
				host: this.options.dialogs.ownerDocument,
				signal: this.#events.signal,
				title: this.#t('saveMacrosTitle'),
				message: this.#t('saveMacrosMessage', { extension }),
				confirmLabel: this.#t('yes'),
				cancelLabel: this.#t('no'),
			});
			if (this.#disposed || revision !== this.#revision)
				throw new Error('The VBA project changed while saving.');
			if (!keep) {
				this.options.onNotice(this.#t('noticeMacrosDropped'));
				return false;
			}
			this.#allowMacroSave = true;
			this.options.onNotice(this.#t('noticeMacroEnabled', { extension }));
		}
		return true;
	}

	macroSecurity(): void {
		this.#showTrust();
		void alertDialog({
			host: this.options.dialogs,
			title: this.#t('securityTitle'),
			message: this.#t('securityOn'),
		});
	}

	dispose(): void {
		this.#disposed = true;
		this.#events.abort();
		this.#runner.dispose();
		this.#clearTrust();
		this.#macros?.remove();
		this.#editor?.remove();
	}
}
