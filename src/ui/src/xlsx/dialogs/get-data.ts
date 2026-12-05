// Data > Get Data > From Text/CSV and From Workbook: a file the user picks becomes a new sheet
// holding a table. Reuses the CSV and workbook loaders; formulas, macros and links in the file are
// not imported.
import type { GetDataResult } from 'ooxml-core/xlsx/load';
import { target } from 'ooxml-core/xlsx/ui';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { pickFile } from '../file-commands';
import { field, select } from './fields';
import { showDialog } from './frame';

const ACCEPT = { text: '.csv,.tsv,.txt', workbook: '.xlsx,.xlsm,.xlsb,.xls' } as const;

export async function openGetData(
	ctx: EditorContext,
	props: { kind?: 'text' | 'workbook' },
): Promise<undefined> {
	const t = target(ctx);
	if (!t) return undefined;
	const kind = props.kind ?? 'text';
	const file = await pickFile(ctx.root, ACCEPT[kind]);
	if (!file) return undefined;
	try {
		const { loadWorkbook, importAsTable } = await import('ooxml-core/xlsx/load');
		const source = await loadWorkbook(file.bytes, { fileName: file.name });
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
		const result: GetDataResult = importAsTable(
			t.session,
			source,
			sheet === undefined ? {} : { sheet },
		);
		t.session.workbook.activeSheet = result.sheet;
		ctx.setActiveSheet(result.sheet);
		ctx.toast(
			ctx.t(
				result.truncated ? 'Loaded {name}; some data was cut to fit the limits.' : 'Loaded {name}.',
				{
					name: file.name,
				},
			),
			result.truncated ? 'warning' : 'info',
		);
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
