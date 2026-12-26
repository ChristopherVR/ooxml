// The windows of one workbook (View > New Window): what each shows, without a DOM. The first window
// keeps its views in the workbook (`Worksheet.view`), so files, undo steps and rooms see what they
// always saw. A further window owns a view of each sheet, which no room or file receives; its view
// edits are not undo steps. Its frozen panes move with their cells (`freeze.ts`).
import type { EditSession, SheetView, Worksheet } from '../index';
import {
	normalFreeze,
	normalSplit,
	patchedView,
	putFreeze,
	putSplit,
	viewWithState,
} from '../edit/view-state';
import { addWindowView, type WindowView } from '../freeze';
import type { Selection, WindowViews } from './context';

/** Where a window stood when another one took the focus. */
export interface WindowPlace {
	/** The sheet the window shows; its index follows sheets that are moved or deleted. */
	sheet: Worksheet | undefined;
	/** Pixels, as the grid's scroller holds them: below 0 across for a right-to-left sheet. */
	scrollLeft: number;
	scrollTop: number;
	selection?: Selection;
}

/** The views of a window that is not the workbook's first one. */
export class SheetWindowViews implements WindowViews {
	readonly #views = new Map<Worksheet, WindowView>();
	readonly #leave: (() => void)[] = [];
	readonly #sheetAt: (index: number) => Worksheet | undefined;
	readonly #changed: (sheet: number, label: string) => void;

	constructor(
		sheetAt: (index: number) => Worksheet | undefined,
		changed: (sheet: number, label: string) => void,
	) {
		this.#sheetAt = sheetAt;
		this.#changed = changed;
	}

	/** Starts the window with the view another one has of `sheet`. */
	copy(sheet: Worksheet, from: SheetView): void {
		this.#put(sheet, structuredClone(from));
	}

	/** The window is closed: edits no longer move its panes. */
	release(): void {
		for (const leave of this.#leave.splice(0)) leave();
	}

	/** The window's view of `sheet`; a sheet added later starts as the first window shows it. */
	viewOf(sheet: Worksheet): SheetView {
		return (this.#views.get(sheet) ?? this.#put(sheet, structuredClone(sheet.view))).view;
	}

	setFreeze: EditSession['setFreeze'] = (s, freeze) =>
		this.#edit(s, 'Freeze panes', (view) => putFreeze(view, normalFreeze(freeze)));

	setSplit: EditSession['setSplit'] = (s, split, topLeft) =>
		this.#edit(s, 'Split window', (view) => putSplit(view, normalSplit(split), topLeft));

	setSheetView: EditSession['setSheetView'] = (s, patch) =>
		this.#edit(s, 'Sheet view', (view) => patchedView(view, patch));

	setViewState: EditSession['setViewState'] = (s, patch) =>
		this.#edit(s, 'View', (view) => viewWithState(view, patch));

	#put(sheet: Worksheet, view: SheetView): WindowView {
		let window = this.#views.get(sheet);
		if (window) window.view = view;
		else {
			window = { view };
			this.#views.set(sheet, window);
			this.#leave.push(addWindowView(sheet, window));
		}
		return window;
	}

	/** Runs a view edit; one that returns a view replaces the window's own. */
	#edit(s: number, label: string, edit: (view: SheetView) => SheetView | undefined | void): void {
		const sheet = this.#sheetAt(s);
		if (!sheet) throw new RangeError(`No sheet at index ${s}`);
		const next = edit(this.viewOf(sheet));
		if (next) this.#put(sheet, next);
		this.#changed(s, label);
	}
}

/** Excel's Arrange Windows choices. */
export type WindowArrangement = 'tiled' | 'horizontal' | 'vertical' | 'cascade';

/** A window's place in the workspace, in percent of its width and height. */
export interface WindowBox {
	left: number;
	top: number;
	width: number;
	height: number;
}

/**
 * Where `count` windows go, in order. Horizontal stacks them, Vertical puts them side by side, and
 * Tiled fills columns, the later columns taking one more window when they do not divide evenly.
 * Cascade overlaps them, each a step further down and right. The exact sizes Excel gives its
 * windows were not measured.
 */
export function arrangeWindows(count: number, arrangement: WindowArrangement): WindowBox[] {
	const n = Math.max(0, Math.floor(count));
	if (n <= 1) return n ? [{ left: 0, top: 0, width: 100, height: 100 }] : [];
	const boxes: WindowBox[] = [];
	if (arrangement === 'cascade') {
		const step = Math.min(6, 30 / (n - 1));
		const size = 100 - step * (n - 1);
		for (let i = 0; i < n; i++)
			boxes.push({ left: step * i, top: step * i, width: size, height: size });
		return boxes;
	}
	const columns =
		arrangement === 'horizontal' ? 1 : arrangement === 'vertical' ? n : Math.ceil(Math.sqrt(n));
	const width = 100 / columns;
	const base = Math.floor(n / columns);
	const longer = n % columns;
	for (let column = 0; column < columns; column++) {
		const rows = base + (column >= columns - longer ? 1 : 0);
		for (let row = 0; row < rows; row++)
			boxes.push({ left: width * column, top: (100 / rows) * row, width, height: 100 / rows });
	}
	return boxes;
}

/** The first visible sheet, or `sheet` itself while the workbook still shows it. */
export function shownSheetIndex(
	sheets: readonly Worksheet[],
	sheet: Worksheet | undefined,
): number {
	const at = sheet ? sheets.indexOf(sheet) : -1;
	if (at >= 0 && sheets[at]!.state === 'visible') return at;
	return Math.max(
		0,
		sheets.findIndex((other) => other.state === 'visible'),
	);
}
