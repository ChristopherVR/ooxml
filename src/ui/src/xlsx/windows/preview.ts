// A window that does not have the focus: the grid painted with that window's own sheet, view and
// selection, over the same workbook. It takes no input itself (its body is inert): a press anywhere
// on it gives it the focus, and the wheel scrolls it.
import {
	auditState,
	createCommandRegistry,
	createDialogRegistry,
	createSelectionModel,
	initialSelection,
	shownSheetIndex,
	type EditorContext,
	type GridController,
	type WindowPlace,
	type WindowViews,
} from 'ooxml-core/xlsx/ui';
import { mountGrid } from '../grid';

export interface WindowPreview {
	/** The element that scrolls the cells. */
	readonly scroller: HTMLElement;
	destroy(): void;
}

const kindOf = (change: unknown): unknown => (change as { kind?: unknown } | undefined)?.kind;

export function mountPreview(
	editor: EditorContext,
	body: HTMLElement,
	views: WindowViews | undefined,
	place: WindowPlace,
): WindowPreview {
	const activeSheet = () => shownSheetIndex(editor.workbook()?.sheets ?? [], place.sheet);
	const sheet = editor.workbook()?.sheets[activeSheet()];
	const saved = place.sheet === sheet ? place.selection : undefined;
	const listeners = new Set<(change: unknown) => void>();
	let grid: GridController | undefined;
	// The prototype keeps everything a window shares: the workbook, its session and the language.
	const ctx: EditorContext = Object.assign(Object.create(editor) as EditorContext, {
		activeSheet,
		windowViews: () => views,
		selection: createSelectionModel(
			saved
				? { ...saved, sheet: activeSheet() }
				: initialSelection(
						activeSheet(),
						editor.workbook(),
						sheet && (views?.viewOf(sheet) ?? sheet.view),
					),
		),
		readOnly: () => true,
		grid: () => grid,
		attachGrid: (next: GridController) => {
			grid = next;
		},
		onModelChange(listener: (change: unknown) => void) {
			listeners.add(listener);
			return () => {
				listeners.delete(listener);
			};
		},
		requestRender: () => {},
		emit: () => true,
		macroShortcut: () => undefined,
		runAssignedMacro: () => false,
		remoteSelections: () => [],
		commands: createCommandRegistry(() => ctx),
		dialogs: createDialogRegistry(() => ctx),
	});
	auditState(ctx).rules = auditState(editor).rules;
	const unmount = mountGrid(ctx, body);
	const scroller = body.querySelector<HTMLElement>('.xg-scroller')!;
	// `part="grid"` names the live grid, for hosts and for the commands that measure it.
	body.querySelector('.xg-root')?.removeAttribute('part');
	const send = (change: unknown) => {
		for (const listener of [...listeners]) listener(change);
	};
	send({ kind: 'window', place });
	const scrolled = () => {
		place.scrollLeft = scroller.scrollLeft;
		place.scrollTop = scroller.scrollTop;
	};
	scroller.addEventListener('scroll', scrolled, { passive: true });
	// Another window changing its sheet or taking the focus changes nothing here.
	const off = editor.onModelChange((change) => {
		if (kindOf(change) !== 'window' && kindOf(change) !== 'sheet') send(change);
	});
	return {
		scroller,
		destroy() {
			scrolled();
			scroller.removeEventListener('scroll', scrolled);
			off();
			unmount();
		},
	};
}
