import { loadModule } from 'ooxml-core/visio/ui';
import type { ViewerController } from './controller';
import type { InsertDialog } from './viewer-insert-dialog';
import {
	createImportDialog,
	DataFilePicker,
	readTable,
	readWorkbook,
	type DataFileHandle,
	type DataSourceOptions,
	type PickedFile,
} from './viewer-data-import';
import type { ViewerDataLinks } from './viewer-data-links';

export type Run = (action: () => Promise<void>, success: string) => void;

/** Where the rows of a recordset came from. */
export interface DataSource {
	name: string;
	handle?: DataFileHandle;
	options: DataSourceOptions;
}

/**
 * Quick Import, Custom Import and Refresh All. A recordset remembers how it was read and, when
 * the browser offers one, its File System Access handle; without a handle Refresh asks for the
 * file again, because a page cannot re-read a local path by itself.
 */
export class ViewerDataSources {
	readonly picker: DataFilePicker;
	readonly importer: InsertDialog;
	showExternalDataAfterImport = true;
	#sources = new Map<string, DataSource>();
	#pendingImport:
		| { picked: PickedFile; workbook: Awaited<ReturnType<typeof readWorkbook>> }
		| undefined;
	constructor(
		root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly announce: (message: string) => void,
		private readonly run: Run,
		private readonly links: ViewerDataLinks,
	) {
		this.picker = new DataFilePicker(root);
		this.importer = createImportDialog(root, (button) => void this.#customImport(button));
	}
	async import(mode: 'quick' | 'custom' | 'link'): Promise<void> {
		const picked = await this.picker.pick();
		if (!picked) return;
		let workbook;
		try {
			workbook = await readWorkbook(picked.file);
		} catch (error) {
			return this.announce(
				`${picked.file.name} cannot be imported: ${error instanceof Error ? error.message : 'unreadable file'}`,
			);
		}
		const name = picked.file.name.slice(0, 255);
		if (mode !== 'custom')
			return this.#importTable(picked, workbook, { sheet: 0, range: '', header: true }, name, {
				reveal: mode === 'link' || this.showExternalDataAfterImport,
			});
		this.#pendingImport = { picked, workbook };
		(this.importer.fields.get('name') as HTMLInputElement).value = name;
		this.importer.choices(
			'sheet',
			workbook.sheets.map((_, index) => String(index)),
			'0',
			{ labels: workbook.sheets.map((sheet) => sheet.name), none: false },
		);
		(this.importer.fields.get('range') as HTMLInputElement).value = '';
		(this.importer.fields.get('key') as HTMLInputElement).value = '';
		(this.importer.fields.get('header') as HTMLInputElement).checked = true;
		this.importer.error.textContent = '';
		this.importer.dialog.show();
		this.importer.fields.get('name')!.focus();
	}
	async #customImport(button: string): Promise<void> {
		const pending = this.#pendingImport;
		if (button === 'Cancel' || !pending) return this.importer.dialog.close();
		const name = this.importer.value('name').trim();
		if (!name) return void (this.importer.error.textContent = 'Type a name for the recordset.');
		const options = {
			sheet: Number(this.importer.value('sheet')) || 0,
			range: this.importer.value('range'),
			header: this.importer.checked('header'),
		};
		const key = this.importer.value('key').trim();
		try {
			const table = readTable(pending.workbook, options);
			if (key && !table.columns.some((column) => column.name === key || column.label === key))
				throw new Error(`The data has no column named ${key}.`);
		} catch (error) {
			return void (this.importer.error.textContent =
				error instanceof Error ? error.message : String(error));
		}
		this.importer.dialog.close();
		this.#pendingImport = undefined;
		await this.#importTable(pending.picked, pending.workbook, options, name, { key });
	}
	async #importTable(
		picked: PickedFile,
		workbook: Awaited<ReturnType<typeof readWorkbook>>,
		options: DataSourceOptions,
		name: string,
		{
			key = '',
			reveal = this.showExternalDataAfterImport,
		}: { key?: string; reveal?: boolean } = {},
	): Promise<void> {
		const { document, pageIndex } = this.controller.state;
		const page = document?.pages[pageIndex];
		if (!page) return;
		let table;
		try {
			table = readTable(workbook, options);
		} catch (error) {
			return this.announce(
				`${picked.file.name} cannot be imported: ${error instanceof Error ? error.message : String(error)}`,
			);
		}
		const column = key
			? table.columns.find((item) => item.name === key || item.label === key)
			: undefined;
		const csv = /\.(csv|txt)$/i.test(picked.file.name);
		const range = options.range.trim().toUpperCase();
		const before = new Set(
			(this.controller.state.document?.dataRecordsets ?? []).map((set) => set.id),
		);
		const summary = `Imported ${table.rows.length} rows from ${picked.file.name}.`;
		this.run(
			async () => {
				await this.controller.applyEdits([
					{
						type: 'import-data-recordset',
						pageId: page.id,
						name,
						...table,
						// Saved as the recordset's data connection, command and primary key.
						source: {
							kind: csv ? 'csv' : 'workbook',
							fileName: picked.file.name,
							...(csv ? {} : { sheet: workbook.sheets[options.sheet]?.name ?? 'Sheet1' }),
							...(range ? { range } : {}),
						},
						...(column ? { primaryKey: column.name } : {}),
					},
				]);
				const added = (this.controller.state.document?.dataRecordsets ?? []).find(
					(set) => !before.has(set.id),
				);
				if (!added) return;
				this.#sources.set(added.id, {
					name: picked.file.name,
					options,
					...(picked.handle ? { handle: picked.handle } : {}),
				});
				this.links.selectRecordset(added.id, reveal);
			},
			reveal || !this.links.pane.hidden
				? summary + ' Drag a row onto a shape to link it.'
				: summary,
		);
	}
	/** Refresh All, whose code is loaded with its first use. */
	async refresh(): Promise<void> {
		try {
			const { refreshData } = await loadModule(() => import('./data-refresh'));
			if (this.controller.destroyed) return;
			await refreshData(
				this.controller,
				this.#sources,
				this.links.activeId,
				this.picker,
				async (file, options) => readTable(await readWorkbook(file), options),
				this.announce,
				this.run,
			);
		} catch (error) {
			this.announce(error instanceof Error ? error.message : String(error));
		}
	}
}
