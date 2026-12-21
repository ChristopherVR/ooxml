// Data > Queries & Connections (Refresh All, Edit Links) and Get Data. The Excel UI adds the
// Queries & Connections pane command itself. The dialogs load on demand; data comes only from what the user picks or the host supplies.
import { externalLinksOf } from '../../links/external-eval';
import type { GetDataSourceKind } from '../../../embedding/data-sources';
import type { Command } from '../commands';
import type { EditorContext } from '../context';
import { icon } from './icons';
import { editing, viewing } from './util';

const NO_POWER_QUERY =
	'This editor reads local files only; other data sources need Power Query in Microsoft Excel.';

/** A Get Data source only a host can read; without its provider it is off with the reason. */
const hostSource = (kind: GetDataSourceKind, label: string): Command => {
	const served = (ctx: EditorContext) =>
		ctx.dataSources?.()?.getData?.kinds.includes(kind) === true;
	return editing({
		id: `data.get-data-${kind}`,
		label,
		enabled: served,
		unavailable: (ctx) => (served(ctx) ? undefined : NO_POWER_QUERY),
		run: (ctx) => void ctx.dialogs.open('get-data', { kind }),
	});
};

export function connectionCommands(): Command[] {
	return [
		editing({
			id: 'data.get-data-text',
			label: 'From Text/CSV',
			icon: icon('getData'),
			run: (ctx) => void ctx.dialogs.open('get-data', { kind: 'text' }),
		}),
		editing({
			id: 'data.get-data-workbook',
			label: 'From Workbook',
			icon: icon('getData'),
			run: (ctx) => void ctx.dialogs.open('get-data', { kind: 'workbook' }),
		}),
		hostSource('web', 'From Web'),
		hostSource('database', 'From Database'),
		hostSource('other', 'From Other Sources'),
		editing({
			id: 'data.refresh-all',
			label: 'Refresh All',
			icon: icon('refreshAll'),
			description: 'Refresh connections (when the host provides data), pivots and formulas.',
			run: (ctx) => void ctx.dialogs.open('refresh-all'),
		}),
		viewing({
			id: 'data.edit-links',
			label: 'Edit Links',
			icon: icon('editLinks'),
			description: 'Update, change or break the links to other workbooks.',
			enabled: (ctx) => {
				const workbook = ctx.workbook();
				return !!workbook && externalLinksOf(workbook).length > 0;
			},
			unavailable: 'This workbook has no links to other files.',
			run: (ctx) => void ctx.dialogs.open('edit-links'),
		}),
	];
}
