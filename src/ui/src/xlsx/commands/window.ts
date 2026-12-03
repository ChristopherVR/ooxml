// View > Window and Macros. The browser editor shows one window per workbook, so New Window,
// Arrange All, Hide, Unhide, View Side by Side and Switch Windows are present as in Excel but
// disabled with that reason: they would need a host that can show the same workbook twice.
// Macros are never run; the button says whether the workbook carries any.
import { icon, viewing, type Command, type EditorContext } from 'ooxml-core/xlsx/ui';

const ONE_WINDOW =
	'This editor shows one window per workbook. Open the workbook in another browser tab to see it twice.';

const hasMacros = (ctx: EditorContext): boolean =>
	ctx.workbook()?.format === 'xlsm' ||
	[...(ctx.workbook()?.source?.parts.keys() ?? [])].some(
		(name) => name.toLowerCase() === 'xl/vbaproject.bin',
	);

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
			enabled: () => false,
			unavailable: (ctx) =>
				hasMacros(ctx)
					? 'This workbook has macros. They are kept when you save but never run or listed here.'
					: 'This workbook has no macros.',
			run: () => undefined,
		}),
	];
}
