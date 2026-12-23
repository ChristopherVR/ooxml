// View > Window and Macros. The windows of a workbook load on the first New Window
// (`windows/controller.ts`); until then the commands that need a second one say so.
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
import { hasWindowHost, openWindows, windowsOf } from '../windows/host';
import { loadDialog } from '../dialogs/on-demand';

const ONE_WINDOW = 'The workbook has one window. Use New Window to open another one.';
const NOT_COMPARED = 'Turn on View Side by Side first.';
const NONE_HIDDEN = 'No window of this workbook is hidden.';
/** The workbook must keep a window on screen, and a sixteenth window is the last (`MAX_WINDOWS`). */
const LAST_SHOWN = 'The last visible window of the workbook cannot be hidden.';
const MOST_WINDOWS = 16;

const visibleWindows = (ctx: EditorContext): number => windowsOf(ctx)?.visible.length ?? 1;
const several = (ctx: EditorContext): boolean => visibleWindows(ctx) > 1;
const compared = (ctx: EditorContext): boolean => windowsOf(ctx)?.sideBySide === true;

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
	const window = (
		id: string,
		label: string,
		glyph: Parameters<typeof icon>[0],
		more: Pick<Command, 'enabled' | 'unavailable' | 'checked' | 'run'>,
	): Command => viewing({ id, label, icon: icon(glyph), ...more });
	const dialogs = (ctx: EditorContext) => loadDialog(ctx, () => import('../windows/dialogs'));
	return [
		window('view.new-window', 'New Window', 'newWindow', {
			enabled: (ctx) => hasWindowHost(ctx) && (windowsOf(ctx)?.list.length ?? 1) < MOST_WINDOWS,
			run: async (ctx) => void (await openWindows(ctx))?.open(),
		}),
		window('view.arrange-all', 'Arrange All', 'arrangeAll', {
			enabled: several,
			unavailable: ONE_WINDOW,
			run: async (ctx) => {
				const loaded = await dialogs(ctx);
				const windows = windowsOf(ctx);
				if (windows) await loaded?.arrangeDialog(ctx, windows);
			},
		}),
		window('view.hide-window', 'Hide', 'hideWindow', {
			enabled: several,
			unavailable: LAST_SHOWN,
			run: (ctx) => void windowsOf(ctx)?.hide(),
		}),
		window('view.unhide-window', 'Unhide', 'unhideWindow', {
			enabled: (ctx) => !!windowsOf(ctx)?.hidden.length,
			unavailable: NONE_HIDDEN,
			run: async (ctx) => {
				const loaded = await dialogs(ctx);
				const windows = windowsOf(ctx);
				if (windows?.hidden.length) await loaded?.unhideDialog(ctx, windows);
			},
		}),
		window('view.side-by-side', 'View Side by Side', 'sideBySide', {
			enabled: several,
			unavailable: ONE_WINDOW,
			checked: compared,
			run: async (ctx) => {
				const loaded = await dialogs(ctx);
				const windows = windowsOf(ctx);
				if (windows) await loaded?.toggleSideBySide(ctx, windows);
			},
		}),
		window('view.synchronous-scrolling', 'Synchronous Scrolling', 'syncScrolling', {
			enabled: compared,
			unavailable: NOT_COMPARED,
			checked: (ctx) => windowsOf(ctx)?.scrollTogether === true,
			run: (ctx) => {
				const windows = windowsOf(ctx);
				if (windows) windows.scrollTogether = !windows.scrollTogether;
			},
		}),
		window('view.reset-window-position', 'Reset Window Position', 'resetWindows', {
			enabled: compared,
			unavailable: NOT_COMPARED,
			run: (ctx) => windowsOf(ctx)?.resetPositions(),
		}),
		window('view.switch-windows', 'Switch Windows', 'switchWindows', {
			enabled: several,
			unavailable: ONE_WINDOW,
			run: async (ctx) => {
				const loaded = await dialogs(ctx);
				const windows = windowsOf(ctx);
				if (windows) loaded?.switchWindows(ctx, windows);
			},
		}),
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
					const loaded = await loadDialog(ctx, () => import('../dialogs/kept-macro'));
					await loaded?.showKeptMacro(ctx, selected.t.workbook, selected.kept);
					return;
				}
				const loaded = await loadDialog(ctx, () => import('../dialogs/button-macro'));
				if (selectedButton(ctx)?.button === selected.button)
					await loaded?.openButtonMacro(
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
