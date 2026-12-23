// Data > Get Data. From Text/CSV and From Workbook: a file the user picks becomes a new sheet
// holding a table. Reuses the CSV and workbook loaders; formulas, macros and links in the file are
// not imported. The other sources come from the host's `dataSources.getData` provider.
import type { GetDataSourceKind } from 'ooxml-core/embedding';
import type { GetDataResult } from 'ooxml-core/xlsx/load';
import { target } from 'ooxml-core/xlsx/ui';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { pickFile } from '../file-commands';
import { csvImportOptions } from '../csv-preferences';
import { field, select } from './fields';
import { showDialog } from './frame';
import { callProvider } from './provider-call';

export interface GetDataProps {
	kind?: 'text' | 'workbook' | GetDataSourceKind;
}

type Target = NonNullable<ReturnType<typeof target>>;

const ACCEPT = { text: '.csv,.tsv,.txt', workbook: '.xlsx,.xlsm,.xlsb,.xls' } as const;

function showConversionWarnings(ctx: EditorContext, warnings: readonly string[]): void {
	const doc = ctx.host.ownerDocument;
	const list = doc.createElement('ul');
	list.className = 'xve-checklist';
	const shown = warnings.slice(0, 20);
	for (const warning of shown) {
		const item = doc.createElement('li');
		item.textContent = warning;
		list.append(item);
	}
	const body: HTMLElement[] = [list];
	if (shown.length < warnings.length) {
		const more = doc.createElement('p');
		more.textContent = ctx.t('Showing {shown} of {count} conversion warnings.', {
			shown: shown.length,
			count: warnings.length,
		});
		body.push(more);
	}
	void showDialog(ctx, {
		name: 'csv-conversions',
		heading: 'CSV conversion warnings',
		body,
		okLabel: null,
	});
}

/** The host shows its own picker here, so it gets longer than a refresh. */
const HOST_PICKER_TIMEOUT_MS = 15 * 60_000;

function showLoaded(ctx: EditorContext, t: Target, result: GetDataResult, name: string): void {
	// The workbook opens on the sheet of its first window.
	if (!ctx.windowViews?.()) t.session.workbook.activeSheet = result.sheet;
	ctx.setActiveSheet(result.sheet);
	ctx.toast(
		ctx.t(
			result.truncated ? 'Loaded {name}; some data was cut to fit the limits.' : 'Loaded {name}.',
			{ name },
		),
		result.truncated ? 'warning' : 'info',
	);
}

/** From Web, From Database and From Other Sources: the host reads the source. */
async function openHostSource(ctx: EditorContext, kind: GetDataSourceKind): Promise<undefined> {
	const t = target(ctx);
	const provider = ctx.dataSources?.()?.getData;
	if (!t || !provider?.kinds.includes(kind)) return undefined;
	try {
		const { importHostTable } = await import('ooxml-core/xlsx/load');
		const { REFRESH_MAX_COLUMNS, REFRESH_MAX_ROWS } = await import('ooxml-core/xlsx/links');
		const data = await callProvider(
			(signal) =>
				provider.load({
					kind,
					maxRows: REFRESH_MAX_ROWS,
					maxColumns: REFRESH_MAX_COLUMNS,
					signal,
				}),
			HOST_PICKER_TIMEOUT_MS,
		);
		// The user cancelled, or another workbook was opened while the host was reading.
		if (!data || ctx.session() !== t.session) return undefined;
		if (ctx.readOnly()) throw new Error('This workbook is read only.');
		const result = importHostTable(t.session, data);
		showLoaded(ctx, t, result, t.workbook.sheets[result.sheet]?.name ?? '');
	} catch (error) {
		ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), 'warning');
	}
	return undefined;
}

export async function openGetData(ctx: EditorContext, props: GetDataProps): Promise<undefined> {
	const t = target(ctx);
	if (!t) return undefined;
	const kind = props.kind ?? 'text';
	if (kind !== 'text' && kind !== 'workbook') return openHostSource(ctx, kind);
	const file = await pickFile(ctx.root, ACCEPT[kind]);
	if (!file) return undefined;
	try {
		const { loadWorkbook, importAsTable } = await import('ooxml-core/xlsx/load');
		const source = await loadWorkbook(file.bytes, {
			fileName: file.name,
			csv: csvImportOptions(),
		});
		let sheet: number | undefined;
		const named = source.sheets.filter((s) => s.rows.size > 0);
		if (kind === 'workbook' && named.length > 1) {
			const picker = select(
				ctx,
				named.map((s) => [String(source.sheets.indexOf(s)), s.name] as const),
				undefined,
				true,
			);
			const chosen = await showDialog<number>(ctx, {
				name: 'get-data-sheet',
				heading: 'Select Sheet',
				body: [field(ctx, 'Sheet:', picker)],
				opened: () => picker.focus(),
				submit: () => Number(picker.value),
			});
			if (chosen === undefined) return undefined;
			sheet = chosen;
		}
		if (target(ctx)?.session !== t.session) return undefined;
		const result: GetDataResult = importAsTable(
			t.session,
			source,
			sheet === undefined ? {} : { sheet },
		);
		showLoaded(ctx, t, result, file.name);
		if (source.format === 'csv' && source.warnings.length)
			showConversionWarnings(ctx, source.warnings);
	} catch (error) {
		const { GetDataError } = await import('ooxml-core/xlsx/load');
		const message =
			error instanceof GetDataError
				? error.message
				: `${ctx.t('The file could not be loaded.')} ${error instanceof Error ? error.message : ''}`;
		ctx.toast(ctx.t(message.trim()), 'warning');
	}
	return undefined;
}
