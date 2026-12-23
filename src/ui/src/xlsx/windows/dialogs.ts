// The dialogs and the menu of View > Window: Arrange Windows, Unhide, the window to compare with,
// and the list of Switch Windows.
import type { EditorContext, WindowArrangement } from 'ooxml-core/xlsx/ui';
import { checkbox, nextId, radios, text } from '../dialogs/fields';
import { showDialog } from '../dialogs/frame';
import { pickDialog } from '../dialogs/prompts';
import { openMenu } from '../ribbon/popover';
import type { OpenWindow, WorkbookWindows } from './controller';

const ARRANGEMENTS: readonly (readonly [WindowArrangement, string])[] = [
	['tiled', 'Tiled'],
	['horizontal', 'Horizontal'],
	['vertical', 'Vertical'],
	['cascade', 'Cascade'],
];

export function arrangeDialog(ctx: EditorContext, windows: WorkbookWindows): Promise<unknown> {
	const choice = radios(ctx, 'Arrange', ARRANGEMENTS, 'tiled');
	// The editor has no windows of another workbook to leave out, so the choice is made.
	const own = checkbox(ctx, 'Windows of active workbook', true);
	const why = text(ctx, 'The editor shows one workbook, so only its windows are arranged.');
	why.id = nextId('own-windows');
	own.input.disabled = true;
	own.input.setAttribute('aria-describedby', why.id);
	return showDialog<true>(ctx, {
		name: 'arrange-windows',
		heading: 'Arrange Windows',
		body: [choice.element, own.wrapper, why],
		opened: () => choice.inputs.find((input) => input.checked)?.focus(),
		submit: () => {
			windows.arrange(choice.get() as WindowArrangement);
			return true;
		},
	});
}

/** Picks one of `list` by its title. */
function pickWindow(
	ctx: EditorContext,
	windows: WorkbookWindows,
	list: readonly OpenWindow[],
	names: { name: string; heading: string; label: string },
	apply: (window: OpenWindow) => void,
): Promise<unknown> {
	return pickDialog(ctx, {
		...names,
		items: list.map((window, index) => [String(index), windows.title(window)] as const),
		apply: (value) => {
			const window = list[Number(value)];
			if (window) apply(window);
		},
	});
}

export function unhideDialog(ctx: EditorContext, windows: WorkbookWindows): Promise<unknown> {
	return pickWindow(
		ctx,
		windows,
		windows.hidden,
		{ name: 'unhide-window', heading: 'Unhide', label: 'Unhide window:' },
		(window) => windows.activate(window),
	);
}

/** View Side by Side: on with the other window (asked for when there are several), else off. */
export async function toggleSideBySide(
	ctx: EditorContext,
	windows: WorkbookWindows,
): Promise<void> {
	if (windows.sideBySide) return windows.compare(undefined);
	const others = windows.visible.filter((window) => window !== windows.active);
	if (others.length === 1) return windows.compare(others[0]);
	await pickWindow(
		ctx,
		windows,
		others,
		{
			name: 'compare-windows',
			heading: 'Compare Side by Side',
			label: 'Compare side by side with:',
		},
		(window) => windows.compare(window),
	);
}

/** Switch Windows: the visible windows, the one in use checked, under the ribbon button. */
export function switchWindows(ctx: EditorContext, windows: WorkbookWindows): void {
	const anchor = ctx.root.querySelector<HTMLElement>('[data-command="view.switch-windows"]');
	if (anchor?.getClientRects().length) {
		const entries = windows.visible.map((window) => ({
			label: windows.title(window),
			checked: window === windows.active,
			run: () => void windows.activate(window),
		}));
		openMenu(anchor, entries, ctx.t('Switch Windows'));
		return;
	}
	void pickWindow(
		ctx,
		windows,
		windows.visible,
		{ name: 'switch-windows', heading: 'Switch Windows', label: 'Window' },
		(window) => windows.activate(window),
	);
}
