// View > Window and Macros. The browser editor shows one window per workbook, so New Window,
// Arrange All, Hide, Unhide, View Side by Side and Switch Windows are present as in Excel but
// disabled with that reason: they would need a host that can show the same workbook twice.
import { canReplaceMacro, drawingMacro, groupKeptMacros, keptMacro } from 'ooxml-core/xlsx';
import {
	editing,
	icon,
	target,
	viewing,
	type Command,
	type EditorContext,
} from 'ooxml-core/xlsx/ui';
import { requestVbaCommand } from '../../vba/product';
import { selectedDrawings } from '../drawing-selection';

const ONE_WINDOW =
	'This editor shows one window per workbook. Open the workbook in another browser tab to see it twice.';

function selectedButton(ctx: EditorContext) {
	const t = target(ctx);
	const indices = selectedDrawings(ctx);
	const index = indices[0];
	if (
		!t ||
		index === undefined ||
		indices.length !== 1 ||
		ctx.collaborationActive?.() ||
		ctx.host.hasAttribute('disable-macros')
	)
		return undefined;
	const button = t.ws.drawings[index];
	if (!button) return undefined;
	// What Assign Macro can only describe: a group's members, or an ambiguous target.
	const own = keptMacro(button);
	const kept = own ? (canReplaceMacro(button) ? [] : [own]) : [...groupKeptMacros(button).values()];
	return own || kept.length || drawingMacro(button) !== undefined
		? { t, index, button, own, kept }
		: undefined;
}

export function windowCommands(): Command[] {
	const window = (id: string, label: string, glyph: Parameters<typeof icon>[0]): Command =>
		viewing({
			id,
			label,
			icon: icon(glyph),
			enabled: () => false,
			unavailable: ONE_WINDOW,
			run: () => undefined,
		});
	return [
		window('view.new-window', 'New Window', 'newWindow'),
		window('view.arrange-all', 'Arrange All', 'arrangeAll'),
		window('view.hide-window', 'Hide', 'hideWindow'),
		window('view.unhide-window', 'Unhide', 'unhideWindow'),
		window('view.side-by-side', 'View Side by Side', 'sideBySide'),
		window('view.switch-windows', 'Switch Windows', 'switchWindows'),
		viewing({
			id: 'view.macros',
			label: 'Macros',
			icon: icon('macros'),
			enabled: (ctx) => !!ctx.workbook() && !ctx.host.hasAttribute('disable-macros'),
			run: (ctx) => requestVbaCommand(ctx.host, 'macros'),
		}),
		editing({
			id: 'view.assign-macro',
			label: 'Assign Macro',
			icon: icon('macros'),
			lock: 'objects',
			enabled: (ctx) => {
				const selected = selectedButton(ctx);
				return !!selected && (!!selected.own || !!selected.kept.length || !!ctx.buttonMacros);
			},
			unavailable: 'Ctrl+click a button, picture, shape or chart to select it.',
			run: async (ctx) => {
				const selected = selectedButton(ctx);
				if (!selected) return;
				if (selected.kept.length) {
					const { showKeptMacro } = await import('../dialogs/kept-macro');
					await showKeptMacro(ctx, selected.t.workbook, selected.kept);
					return;
				}
				const { openButtonMacro } = await import('../dialogs/button-macro');
				if (selectedButton(ctx)?.button === selected.button)
					await openButtonMacro(
						ctx,
						selected.t.session,
						selected.t.sheet,
						selected.index,
						selected.button,
					);
			},
		}),
	];
}
