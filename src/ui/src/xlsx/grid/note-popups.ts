import { formatAddress, type CellAddress, type Comment, type Worksheet } from 'ooxml-core/xlsx';
import { sheetLocked, target, type EditorContext, type GridGeometry } from 'ooxml-core/xlsx/ui';
import { h } from './dom';
import type { GridView } from './grid-view';

const showAll = new WeakMap<EditorContext, WeakSet<Worksheet>>();
const pinned = new WeakMap<EditorContext, WeakMap<Worksheet, Set<string>>>();
const navigated = new WeakMap<EditorContext, { sheet: Worksheet; at: CellAddress }>();
const activeSheet = (ctx: EditorContext) => ctx.workbook()?.sheets[ctx.activeSheet()];

export const isNote = (comment: Comment): boolean => comment.replies === undefined;

const noteShown = (comment: Comment) => comment.noteBox?.visible === true;

/** Whether every note of the sheet is shown: saved with the workbook, or pinned for viewing. */
export function allNotesShown(ctx: EditorContext): boolean {
	const sheet = activeSheet(ctx);
	if (!sheet) return false;
	if (showAll.get(ctx)?.has(sheet)) return true;
	const notes = sheet.comments.filter(isNote);
	return notes.length > 0 && notes.every(noteShown);
}

/** Notes can be saved as shown only where the workbook can be edited; elsewhere the view pins them. */
const canSaveVisibility = (ctx: EditorContext): boolean =>
	!ctx.readOnly() && !sheetLocked(ctx, 'objects');

/** Show All Notes: shows or hides every note of the sheet (saved, undoable), or pins them in a view that cannot edit. */
export function toggleAllNotes(ctx: EditorContext): void {
	const sheet = activeSheet(ctx);
	if (!sheet) return;
	const shown = allNotesShown(ctx);
	let sheets = showAll.get(ctx);
	if (!sheets) showAll.set(ctx, (sheets = new WeakSet()));
	const t = target(ctx);
	if (t && canSaveVisibility(ctx)) {
		sheets.delete(sheet);
		t.session.setNotesVisible(t.sheet, !shown);
	} else if (shown) sheets.delete(sheet);
	else sheets.add(sheet);
	navigated.delete(ctx);
	ctx.grid()?.invalidate();
	ctx.requestRender();
}

const noteKey = (at: CellAddress) => `${at.row}:${at.col}`;

/** Whether the note at `at` is shown by Show/Hide Note (saved with the workbook, or pinned for viewing). */
export function notePinned(ctx: EditorContext, sheet: Worksheet, at: CellAddress): boolean {
	const note = sheet.comments.find((c) => c.address.row === at.row && c.address.col === at.col);
	return (
		(note !== undefined && isNote(note) && noteShown(note)) ||
		(pinned.get(ctx)?.get(sheet)?.has(noteKey(at)) ?? false)
	);
}

/** Show/Hide Note: shows the note at `at` or hides it again, saved and undoable where the workbook can be edited. */
export function toggleNotePinned(ctx: EditorContext, sheet: Worksheet, at: CellAddress): void {
	const t = target(ctx);
	if (t && t.ws === sheet && canSaveVisibility(ctx)) {
		const shown = notePinned(ctx, sheet, at);
		pinned.get(ctx)?.get(sheet)?.delete(noteKey(at));
		t.session.setNotesVisible(t.sheet, !shown, [at]);
	} else {
		let sheets = pinned.get(ctx);
		if (!sheets) pinned.set(ctx, (sheets = new WeakMap()));
		let keys = sheets.get(sheet);
		if (!keys) sheets.set(sheet, (keys = new Set()));
		const key = noteKey(at);
		if (!keys.delete(key)) keys.add(key);
	}
	ctx.grid()?.invalidate();
	ctx.requestRender();
}

export function showNavigatedNote(ctx: EditorContext, sheet: Worksheet, at: CellAddress): void {
	navigated.set(ctx, { sheet, at });
	ctx.grid()?.invalidate();
}

export function renderAnnotation(popup: HTMLElement, comment: Comment): void {
	const { ownerDocument: doc } = popup;
	popup.replaceChildren();
	for (const record of [comment, ...(comment.replies ?? [])]) {
		const author = h(doc, 'b');
		author.textContent = `${record.author}:`;
		popup.append(author, doc.createTextNode(record.text));
	}
}

export function placeAnnotationPopup(
	popup: HTMLElement,
	box: { x: number; y: number; w: number },
	g: Pick<GridGeometry, 'past' | 'width' | 'height'>,
): void {
	const { width, height } = g;
	const x = g.past(box, 6, popup.offsetWidth);
	popup.style.left = `${Math.max(0, Math.min(x, width - popup.offsetWidth))}px`;
	popup.style.top = `${Math.max(0, Math.min(box.y, height - popup.offsetHeight))}px`;
}

export function installNotePopups(view: GridView): () => void {
	const { ctx } = view;
	const popups = new Map<string, HTMLElement>();
	const paint = () => {
		const sheet = view.sheet();
		const g = view.geometry;
		const selected = navigated.get(ctx);
		const all = allNotesShown(ctx);
		const pins = sheet ? pinned.get(ctx)?.get(sheet) : undefined;
		const saved = sheet?.comments.some((c) => isNote(c) && noteShown(c)) ?? false;
		if (!all && selected?.sheet !== sheet && !pins?.size && !saved && !popups.size) return;
		const showing = new Set<string>();
		if (sheet && (all || saved || selected?.sheet === sheet || pins?.size)) {
			const { rows, cols, frozenRows, frozenCols } = view.visible;
			const visibleRows = new Set([...rows, ...frozenRows]);
			const visibleCols = new Set([...cols, ...frozenCols]);
			for (const note of sheet.comments) {
				const at = note.address;
				if (
					!isNote(note) ||
					!visibleRows.has(at.row) ||
					!visibleCols.has(at.col) ||
					(!all &&
						!noteShown(note) &&
						!pins?.has(noteKey(at)) &&
						(selected?.sheet !== sheet || at.row !== selected.at.row || at.col !== selected.at.col))
				)
					continue;
				const box = g.rangeBox({ start: at, end: at });
				if (box.w <= 0 || box.h <= 0 || g.side(box.x, box.w) >= g.width || box.y >= g.height)
					continue;
				const key = `${at.row}:${at.col}`;
				showing.add(key);
				let popup = popups.get(key);
				if (!popup) {
					popup = h(view.doc, 'div', 'xg-popup xg-tip', {
						role: 'note',
						'aria-label': formatAddress(at),
						'data-note': key,
					});
					popups.set(key, popup);
					view.view.append(popup);
				}
				renderAnnotation(popup, note);
				placeAnnotationPopup(popup, box, g);
			}
		}
		for (const [key, popup] of popups) {
			if (showing.has(key)) continue;
			popup.remove();
			popups.delete(key);
		}
	};
	view.hooks.add(paint);
	const offSelection = ctx.selection.onChange(({ active, sheet }) => {
		const note = navigated.get(ctx);
		if (
			note &&
			(note.sheet !== ctx.workbook()?.sheets[sheet] ||
				note.at.row !== active.row ||
				note.at.col !== active.col)
		)
			navigated.delete(ctx);
	});
	return () => {
		offSelection();
		view.hooks.delete(paint);
		for (const popup of popups.values()) popup.remove();
	};
}
