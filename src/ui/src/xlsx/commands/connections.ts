// Data > Queries & Connections: shows or hides the docked pane.
import { hasWorkbook, icon, viewing, type Command } from 'ooxml-core/xlsx/ui';
import { connectionsPaneOpen, toggleConnectionsPane } from '../connections-pane-slot';

export function connectionsPaneCommand(): Command {
	return viewing({
		id: 'data.queries-connections',
		label: 'Queries & Connections',
		icon: icon('connections'),
		description: 'Show the data connections and queries of this workbook.',
		enabled: hasWorkbook,
		checked: connectionsPaneOpen,
		run: (ctx, opener) =>
			toggleConnectionsPane(ctx, opener instanceof HTMLElement ? opener : undefined),
	});
}
