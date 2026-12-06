// View > Window and Macros. The browser editor shows one window per workbook, so New Window,
// Arrange All, Hide, Unhide, View Side by Side and Switch Windows are present as in Excel but
// disabled with that reason: they would need a host that can show the same workbook twice.
import { icon, viewing, type Command } from 'ooxml-core/xlsx/ui';
import { requestVbaCommand } from '../../vba/product';

const ONE_WINDOW =
	'This editor shows one window per workbook. Open the workbook in another browser tab to see it twice.';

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
	];
}
