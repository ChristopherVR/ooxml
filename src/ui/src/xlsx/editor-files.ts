/**
 * Workbook I/O for the element: load (xlsx, xlsm, xlsb, xls, csv through the core's `loadWorkbook`),
 * new, save, download, and the default handlers of the File commands.
 */
import {
	documentSaveMeta,
	saveToStorage,
	type CloudOpenedFile,
	type DocumentSaveReason,
} from 'ooxml-core/embedding';
import { createWorkbook, saveXlsx, type SaveXlsxOptions, type Workbook } from 'ooxml-core/xlsx';
import { contentNotes, createTemplateWorkbook, formatNotes, type TemplateId } from './backstage';
import type { EditorCore } from './editor-core';
import { DEFAULT_FILE_NAME } from './editor-attributes';
import { emit, type FileCommand } from './events';
import {
	announceFileCommand,
	blobFor,
	downloadBytes,
	extensionOf,
	needsExcelPackage,
	pickFile,
	saveExtension,
	withExtension,
	workbookMime,
} from './file-commands';
import { sheetBaseName } from 'ooxml-core/xlsx/ui';
import { confirmDialog } from '../dialog/message-dialogs';
import { printWorkbook } from './print';
import { packagePassword } from './dialogs/package-password';
import type { SaveState } from './title-bar';
import { createWorkbookOpener, type WorkbookOpener } from './workbook-opener';
import { saveProgressLabel } from '../files/save-progress-label';
import { hostFontsSettled } from '../fonts/font-set-events';
import { prepareChartPainter } from './grid/chart-painter';
import { csvImportOptions } from './csv-preferences';

/** Chrome callbacks the file actions report to (title bar save state, backstage). */
export interface FileChrome {
	setSaveState(state: SaveState, detail?: string): void;
	fileNameChanged(): void;
}

const toError = (cause: unknown) => (cause instanceof Error ? cause : new Error(String(cause)));

let sharedOpener: WorkbookOpener | undefined;
/** One opener for every editor on the page, so they share its worker. */
const sharedWorkbookOpener = (): WorkbookOpener => (sharedOpener ??= createWorkbookOpener());
const openWorkbook: WorkbookOpener = (bytes, options) => sharedWorkbookOpener()(bytes, options);

export function reportError(core: EditorCore, cause: unknown): Error {
	const error = toError(cause);
	emit(core.host, 'workbook-error', { error, message: error.message });
	core.shell?.toast(error.message, 'error');
	return error;
}

/**
 * Shows a new workbook model: fresh session, clean state, `workbook-change`. A workbook opened
 * from a file has had its calculation on open already (`calculate` false).
 */
export function showWorkbook(
	core: EditorCore,
	workbook: Workbook,
	fileName: string,
	chrome?: FileChrome,
	calculate = true,
): boolean {
	const calculationStopped = core.setWorkbook(workbook, { calculate });
	core.fileName = fileName;
	chrome?.fileNameChanged();
	chrome?.setSaveState('saved');
	emit(core.host, 'workbook-change', { workbook });
	return calculationStopped;
}

export async function loadInto(
	core: EditorCore,
	bytes: Uint8Array | ArrayBuffer,
	fileName: string | undefined,
	chrome?: FileChrome,
	cloud?: CloudOpenedFile,
	restoring = false,
): Promise<void> {
	const generation = ++core.loadGeneration;
	const limits = core.limits && { ...core.limits };
	const csv = csvImportOptions();
	core.loading = true;
	core.requestRender();
	try {
		// The file's fonts start downloading while it parses.
		core.webfonts.prefetch(bytes);
		let password: string | undefined;
		let workbook: Workbook;
		let calculationStopped = false;
		// Host callbacks live on the page. Wait until the opened workbook is ready to show.
		const deferCalculation = core.imageProvider !== undefined;
		for (;;) {
			try {
				({ workbook, calculationStopped } = await openWorkbook(bytes, {
					deferCalculation,
					csv,
					...(limits === undefined ? {} : { limits }),
					...(fileName ? { fileName } : {}),
					...(password === undefined ? {} : { password }),
				}));
				break;
			} catch (error) {
				if (generation !== core.loadGeneration) return;
				// Password errors come from the format loader, which only such a file loads.
				const { isOoxmlCryptoError } = await import('ooxml-core/xlsx/load');
				if (!isOoxmlCryptoError(error) || error.code === 'data-integrity' || !core.host.isConnected)
					throw error;
				if (error.code === 'incorrect-password')
					core.ctx.toast(core.ctx.t(error.message), 'warning');
				password = await packagePassword(core.ctx);
				if (password === undefined || generation !== core.loadGeneration) return;
			}
		}
		if (generation !== core.loadGeneration) return;
		// The webfont fallback (`googleFonts`, off by default, bounded) and the host's `fonts` wait
		// here, so the workbook is first measured and shown with its faces; `loading` stays true.
		// The chart painter loads alongside, so the charts of the workbook are drawn as it shows.
		await Promise.all([
			core.webfonts.prepare(workbook),
			hostFontsSettled(core.hostFonts),
			prepareChartPainter(workbook),
		]);
		if (generation !== core.loadGeneration) return;
		const stoppedOnPage = showWorkbook(
			core,
			workbook,
			fileName || core.fileName || DEFAULT_FILE_NAME,
			chrome,
			deferCalculation,
		);
		if (workbook.vba?.hasProject || workbook.vba?.suspicious)
			core.vba.document(
				{
					bytes: () => (password === undefined ? bytes : saveXlsx(workbook)),
					suspicious: workbook.vba.suspicious,
				},
				true,
			);
		if (calculationStopped || stoppedOnPage)
			core.shell?.toast(
				core.ctx.t(
					'Formulas were not all recalculated on open because it took too long or needed too much memory. Some values shown are the saved ones; press F9 to recalculate.',
				),
				'warning',
			);
		if (cloud) {
			// Set after showing: showing a workbook drops the previous file's storage and lock.
			core.fileStorage = cloud.storage;
			if (!cloud.canEdit) {
				core.setFileReadOnly(true);
				core.shell?.toast(
					core.ctx.t('This workbook is read-only because the file cannot be edited.'),
					'info',
				);
			}
		}
		if (workbook.warnings.length)
			emit(core.host, 'workbook-warning', { warnings: [...workbook.warnings] });
		const notes = [...formatNotes(workbook, core.ctx.t), ...contentNotes(workbook, core.ctx.t)];
		if (notes[0]) core.shell?.toast(notes[0], 'info');
		// Encrypted originals never produce an unencrypted recovery copy.
		if (fileName && password === undefined)
			core.recovery?.opened({
				name: fileName,
				original: bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes),
				restore: (snapshot) => loadInto(core, snapshot, fileName, chrome, cloud, true),
			});
		if (restoring) {
			core.dirty.set(true);
			chrome?.setSaveState('dirty');
		}
	} catch (cause) {
		if (generation !== core.loadGeneration) return;
		throw reportError(core, cause);
	} finally {
		if (generation === core.loadGeneration) {
			core.loading = false;
			core.requestRender();
		}
	}
}

/** Ask, in an in-app dialog, whether unsaved changes may be discarded. */
function confirmDiscard(core: EditorCore, message: string): Promise<boolean> {
	const t = core.ctx.t;
	return confirmDialog({
		title: t('Unsaved changes'),
		message: t(message),
		confirmLabel: t('Discard'),
		cancelLabel: t('Cancel'),
		tone: 'danger',
		host: core.host,
	});
}

/**
 * Opens a file the user picked in a cloud place: the usual discard confirmation, then the normal
 * load path. The workbook keeps `file.storage` for Save and Save As until another one is shown,
 * and is read-only when the file is (the host's own read-only switch still applies on top).
 */
export async function openCloudFile(
	core: EditorCore,
	file: CloudOpenedFile,
	chrome?: FileChrome,
	confirmed?: () => void,
): Promise<boolean> {
	if (
		core.dirty.dirty &&
		!(await confirmDiscard(core, 'Discard unsaved changes and open another workbook?'))
	)
		return false;
	confirmed?.();
	await loadInto(core, file.bytes, file.fileName, chrome, file);
	return core.fileStorage === file.storage;
}

export function newInto(core: EditorCore, chrome?: FileChrome): void {
	core.loadGeneration++;
	const first = `${sheetBaseName(core.ctx.t)}1`;
	showWorkbook(core, createWorkbook({ sheets: [first] }), DEFAULT_FILE_NAME, chrome);
}

export function templateInto(core: EditorCore, id: TemplateId, chrome?: FileChrome): void {
	core.loadGeneration++;
	const workbook = createTemplateWorkbook(id, core.ctx.t);
	showWorkbook(
		core,
		workbook,
		withExtension(
			core.ctx.t(id === 'todo' ? 'To-do list' : id === 'budget' ? 'Monthly budget' : 'Invoice'),
			'xlsx',
		),
		chrome,
	);
}

export async function saveBytes(
	core: EditorCore,
	format: 'xlsx' | 'csv' | 'ods' = 'xlsx',
	packageKind?: SaveXlsxOptions['packageKind'],
): Promise<Uint8Array> {
	if (!core.workbook) throw new Error('No workbook is open');
	const grid = core.ctx.grid();
	if (grid?.isEditing() && !grid.commitEdit())
		throw new Error(core.ctx.t('Finish or cancel the current cell edit before saving.'));
	// A plain package is written by the main entry; the format loader (CSV, password) loads on use.
	if (format === 'xlsx') {
		const password = core.savePassword;
		const bytes = await core.vba.save(
			await saveXlsx(core.workbook, packageKind ? { packageKind } : {}),
		);
		if (password === undefined) return bytes;
		const { encryptOoxmlPackage } = await import('ooxml-core/crypto');
		return encryptOoxmlPackage(bytes, password);
	}
	const { saveWorkbook } = await import('ooxml-core/xlsx/load');
	return saveWorkbook(core.workbook, format, {
		sheetIndex: core.activeSheet,
		...(format === 'ods'
			? {
					ods: {
						onLoss: () =>
							core.shell?.toast(
								core.ctx.t(
									'Saved as .ods. Features it cannot hold (for example charts, data validation or conditional formatting) were left out.',
								),
								'info',
							),
					},
				}
			: {}),
	});
}

/** The format a workbook named `fileName` is saved in: .ods stays OpenDocument, the rest is .xlsx. */
export const saveFormat = (fileName: string): 'xlsx' | 'ods' =>
	saveExtension(fileName, undefined) === 'ods' ? 'ods' : 'xlsx';

export function requiresExcelSave(core: EditorCore): boolean {
	return needsExcelPackage(core.workbook) || core.vba.hasProjectChanges;
}

export function currentSaveFormat(core: EditorCore): 'xlsx' | 'ods' {
	return requiresExcelSave(core) ? 'xlsx' : saveFormat(core.fileName);
}

export async function saveBlob(core: EditorCore): Promise<Blob> {
	const format = currentSaveFormat(core);
	const bytes = await saveBytes(core, format);
	return blobFor(bytes, withExtension(core.fileName, savedExtension(core, format)));
}

export const savedExtension = (
	core: EditorCore,
	format: 'xlsx' | 'ods',
	packageKind?: SaveXlsxOptions['packageKind'],
): string =>
	format === 'ods'
		? 'ods'
		: (core.vba.savedExtension ?? saveExtension('', core.workbook, packageKind));

function saveAsPackageKind(fileName: string): SaveXlsxOptions['packageKind'] {
	const extension = extensionOf(fileName);
	if (extension === 'xltx' || extension === 'xltm') return 'template';
	if (extension === 'xlsx' || extension === 'xlsm') return 'workbook';
	return undefined;
}

/** Editors with a save pending; a Save or Save As meanwhile is ignored, not queued. */
const saving = new WeakSet<EditorCore>();

/** True while `core` has a save pending. */
export const isSaving = (core: EditorCore): boolean => saving.has(core);

/**
 * Saves to the host's storage when there is one, else to a download named after the workbook;
 * .xls and .csv sources become .xlsx (Excel's notice). An edit made while the save runs keeps the
 * workbook dirty: the saved bytes do not contain it.
 */
async function saveDownload(
	core: EditorCore,
	chrome?: FileChrome,
	reason: DocumentSaveReason = 'save',
	requestedName = core.fileName,
): Promise<void> {
	const acknowledge = core.recovery?.saveAcknowledgement();
	const workbook = core.workbook;
	const source = workbook?.format;
	const packageKind = reason === 'saveAs' ? saveAsPackageKind(requestedName) : undefined;
	const format = reason === 'saveAs' ? saveFormat(requestedName) : currentSaveFormat(core);
	const copyOnly = format === 'ods' && requiresExcelSave(core);
	let name = requestedName;
	// A host that removed Save (`save: false`) never gets `storage.save`: Save As then downloads.
	const storage = core.customization.commands.has('file.save')
		? undefined
		: (core.fileStorage ?? core.storage);
	let edited = false;
	const changed = () => (edited = true);
	saving.add(core);
	try {
		if (copyOnly) {
			const t = core.ctx.t;
			const confirmed = await confirmDialog({
				title: t('Save As'),
				message: t(
					'An .ods copy cannot keep Excel add-ins or macros. Save a copy and keep the original open?',
				),
				confirmLabel: t('Save'),
				cancelLabel: t('Cancel'),
				tone: 'danger',
				host: core.host,
			});
			if (!confirmed || core.workbook !== workbook) return;
		}
		chrome?.setSaveState('saving');
		const bytes = await saveBytes(core, format, packageKind);
		const extension = savedExtension(core, format, packageKind);
		name = withExtension(name, extension);
		core.host.addEventListener('workbook-change', changed);
		if (storage)
			name = await saveToStorage(storage, bytes, {
				...documentSaveMeta(name, reason, workbookMime(name)),
				onProgress: (progress) =>
					chrome?.setSaveState(
						'saving',
						saveProgressLabel(progress, (text) => core.ctx.t(text)),
					),
			});
		else downloadBytes(core.host.ownerDocument, bytes, name);
		if (
			core.workbook === workbook &&
			workbook &&
			packageKind &&
			(extension === 'xlsx' || extension === 'xlsm' || extension === 'xltx' || extension === 'xltm')
		)
			workbook.format = extension;
	} catch (error) {
		chrome?.setSaveState('dirty');
		throw error;
	} finally {
		core.host.removeEventListener('workbook-change', changed);
		saving.delete(core);
	}
	if (core.workbook !== workbook) return;
	if (copyOnly) {
		chrome?.setSaveState(core.dirty.dirty ? 'dirty' : 'saved');
		return;
	}
	if (name !== core.fileName) {
		core.fileName = name;
		chrome?.fileNameChanged();
		const saved = saveFormat(name);
		if (
			source === 'xls' ||
			source === 'xlsb' ||
			source === 'csv' ||
			(source === 'ods' && saved === 'ods')
		)
			core.shell?.toast(
				core.ctx.t(
					saved === 'ods'
						? 'Saved as an OpenDocument Spreadsheet (.ods): {name}. Some features of the original format may differ.'
						: 'Saved as an Excel Workbook (.xlsx): {name}. Some features of the original format may differ.',
					{ name },
				),
				'info',
			);
	}
	if (edited) return chrome?.setSaveState('dirty');
	acknowledge?.(name);
	core.dirty.set(false);
	chrome?.setSaveState(storage ? 'saved' : 'saved-local');
}

export interface FileCommandOptions {
	chrome?: FileChrome;
	openBackstage?(page: 'saveAs'): void;
	/** Share's default: the Share dialog. */
	openShare?(): void;
}

/** The command id (`hiddenActions` / capability id) of each File command. */
const FILE_COMMAND_IDS: Record<FileCommand, string> = {
	new: 'file.new',
	open: 'file.open',
	save: 'file.save',
	saveAs: 'file.save-as',
	export: 'file.export',
	exportCsv: 'file.export-csv',
	print: 'file.print',
	share: 'file.share',
	close: 'file.close',
};

/** Runs a File command unless a host cancels the `file-command` event to handle it itself. */
export async function runFileCommand(
	core: EditorCore,
	command: FileCommand,
	fileName: string | undefined,
	options: FileCommandOptions = {},
): Promise<void> {
	// A command a host capability removed (`save: false` and so on) never runs from any entry
	// point: no `file-command`, no `storage` call.
	if (core.customization.commands.has(FILE_COMMAND_IDS[command])) return;
	if ((command === 'save' || command === 'saveAs') && saving.has(core)) return;
	if (!announceFileCommand(core.host, command, fileName)) return;
	const { chrome } = options;
	const t = core.ctx.t;
	try {
		switch (command) {
			case 'new':
				if (
					core.dirty.dirty &&
					!(await confirmDiscard(core, 'Discard unsaved changes and start a new workbook?'))
				)
					return;
				return newInto(core, chrome);
			case 'open': {
				if (
					core.dirty.dirty &&
					!(await confirmDiscard(core, 'Discard unsaved changes and open another workbook?'))
				)
					return;
				const storage = core.storage;
				const file = storage?.open
					? await storage
							.open()
							.then((opened) => opened && { bytes: opened.bytes, name: opened.fileName })
					: await pickFile(core.host.shadowRoot ?? core.host);
				if (file) await loadInto(core, file.bytes, file.name, chrome);
				return;
			}
			case 'save':
				return await saveDownload(core, chrome);
			case 'saveAs': {
				const name = (fileName ?? '').trim();
				if (!name) return options.openBackstage?.('saveAs');
				return await saveDownload(core, chrome, 'saveAs', name);
			}
			case 'export':
				return downloadBytes(
					core.host.ownerDocument,
					await saveBytes(core, 'xlsx'),
					withExtension(fileName ?? core.fileName, savedExtension(core, 'xlsx')),
				);
			case 'exportCsv': {
				const name = withExtension(fileName ?? core.fileName, 'csv');
				downloadBytes(core.host.ownerDocument, await saveBytes(core, 'csv'), name);
				if ((core.workbook?.sheets.length ?? 0) > 1)
					core.shell?.toast(t('Only the current sheet was saved as CSV.'), 'info');
				return;
			}
			case 'share':
				return options.openShare?.();
			case 'close':
				if (
					core.dirty.dirty &&
					!(await confirmDiscard(core, 'Discard unsaved changes and close this workbook?'))
				)
					return;
				core.loadGeneration++;
				core.setWorkbook(undefined);
				core.fileName = DEFAULT_FILE_NAME;
				chrome?.fileNameChanged();
				chrome?.setSaveState('saved');
				core.requestRender();
				return;
			case 'print':
				if (!core.workbook) return;
				return printWorkbook(
					core.host.ownerDocument,
					core.workbook,
					core.activeSheet,
					core.fileName,
					await core.hostFonts.printFonts(),
				);
		}
	} catch (cause) {
		reportError(core, cause);
	}
}
