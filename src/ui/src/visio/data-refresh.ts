import {
	visioRefreshReport,
	type VisioDataRecordset,
	type VisioEdit,
	type VisioRefreshReport,
} from 'ooxml-core/visio';
import type { ViewerController } from './controller';
import type { DataFilePicker, DataSourceOptions, readTable } from './viewer-data-import';
import type { DataSource, Run } from './viewer-data-sources';

/** Data > Refresh All: reads the sources of the recordsets again and says what became of the links. */
export async function refreshData(
	controller: ViewerController,
	sources: Map<string, DataSource>,
	/** The recordset the External Data pane shows. */
	activeId: string | undefined,
	picker: DataFilePicker,
	/** The rows of a file. Handed in: an import from the code of the page would split that up. */
	read: (file: File, options: DataSourceOptions) => Promise<ReturnType<typeof readTable>>,
	announce: (message: string) => void,
	run: Run,
): Promise<void> {
	const { document, pageIndex } = controller.state;
	const sets = document?.dataRecordsets ?? [];
	const page = document?.pages[pageIndex];
	if (!sets.length || !page) return announce('There is no external data to refresh.');
	const edits: VisioEdit[] = [];
	const reports: { set: VisioDataRecordset; report: VisioRefreshReport }[] = [];
	const missing: VisioDataRecordset[] = [];
	for (const set of sets) {
		const source = sources.get(set.id);
		if (!source?.handle) {
			missing.push(set);
			continue;
		}
		try {
			const table = await read(await source.handle.getFile(), source.options);
			const report = visioRefreshReport(set, table.columns, table.rows);
			if (report.keyMissing)
				return announce(
					`${set.name} cannot be refreshed: the data has no ${report.key} column, its unique identifier.`,
				);
			reports.push({ set, report });
			edits.push({
				type: 'refresh-data-recordset',
				pageId: page.id,
				recordsetId: set.id,
				...table,
			});
		} catch (error) {
			return announce(
				`${set.name} cannot be refreshed: ${error instanceof Error ? error.message : String(error)}`,
			);
		}
	}
	const active = missing.find((set) => set.id === activeId) ?? missing[0];
	if (!edits.length && active) {
		// Without a saved file handle the browser cannot read the original path again.
		announce(
			`Choose ${active.name} again to refresh it; this browser cannot re-read the original file.`,
		);
		const picked = await picker.pick();
		if (!picked) return;
		try {
			const options = sources.get(active.id)?.options ?? {
				sheet: 0,
				range: '',
				header: true,
			};
			const table = await read(picked.file, options);
			const report = visioRefreshReport(active, table.columns, table.rows);
			if (report.keyMissing)
				return announce(
					`${active.name} cannot be refreshed: the data has no ${report.key} column, its unique identifier.`,
				);
			reports.push({ set: active, report });
			sources.set(active.id, {
				name: picked.file.name,
				options,
				...(picked.handle ? { handle: picked.handle } : {}),
			});
			edits.push({
				type: 'refresh-data-recordset',
				pageId: page.id,
				recordsetId: active.id,
				...table,
			});
		} catch (error) {
			return announce(
				`${picked.file.name} cannot be read: ${error instanceof Error ? error.message : String(error)}`,
			);
		}
	}
	run(
		() => controller.applyEdits(edits),
		`Refreshed ${edits.length === 1 ? '1 recordset' : `${edits.length} recordsets`}${missing.length && edits.length < sets.length ? '; choose the other files again to refresh them' : ''}.${reports.map(refreshNote).join('')}`,
	);
}

/** What a refresh did to linked shapes: how rows were matched and which links were lost. */
function refreshNote({ set, report }: { set: VisioDataRecordset; report: VisioRefreshReport }) {
	const lost = report.unmatched.length;
	const by = report.key ? `by ${report.key}` : 'by row order';
	const parts = [`${set.name}: matched ${report.matched} linked shapes ${by}`];
	if (lost)
		parts.push(
			`${lost} linked ${lost === 1 ? 'shape has' : 'shapes have'} no matching row and ${lost === 1 ? 'was' : 'were'} unlinked (shape ${report.unmatched
				.slice(0, 5)
				.map((link) => link.shapeId)
				.join(', ')}${lost > 5 ? ', ...' : ''})`,
		);
	if (report.added)
		parts.push(`${report.added} new ${report.added === 1 ? 'row' : 'rows'} to link`);
	return ` ${parts.join('; ')}.`;
}
