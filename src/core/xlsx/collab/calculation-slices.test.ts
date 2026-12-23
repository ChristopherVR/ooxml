// Sharing while a recalculation is paused: peers never keep a result from before the edit, and
// the end of the calculation alone sends nothing and records no undo step.
import { expect, it } from 'vitest';
import * as Y from 'yjs';
import { getCell, putCell } from '../cells';
import { createEditSession } from '../edit/session';
import { createWorkbook } from '../workbook';
import { type WorkbookCollabHost, bindWorkbookSession } from './bind';

const ROWS = 30;

function peer(recalc: boolean, adopt?: Y.Doc) {
	const doc = new Y.Doc();
	if (adopt) Y.applyUpdate(doc, Y.encodeStateAsUpdate(adopt));
	const workbook = createWorkbook();
	if (!adopt) {
		const sheet = workbook.sheets[0]!;
		putCell(sheet, 0, 0, { value: 1 });
		for (let r = 0; r < ROWS; r++)
			putCell(sheet, r, 1, { formula: r ? `B${r}+A1` : 'A1', value: null });
	}
	const edit = createEditSession(workbook, { recalc, calculationSlice: 0 });
	if (!adopt) edit.calculateNow({ full: true });
	const host = {
		doc,
		synced: true,
		canWrite: () => true,
		on: () => () => undefined,
		updatePresence: () => undefined,
		peers: () => [],
	} as unknown as WorkbookCollabHost;
	const binding = bindWorkbookSession(host, edit);
	const value = (row: number, col: number) =>
		getCell(edit.workbook.sheets[0]!, row, col)?.value ?? null;
	return { doc, edit, binding, value, calculation: edit.calculation! };
}

const send = (from: Y.Doc, to: Y.Doc) =>
	Y.applyUpdate(to, Y.encodeStateAsUpdate(from, Y.encodeStateVector(to)));

it('sends the final results of formulas entered while it ran', () => {
	const a = peer(true);
	// A peer that does not calculate shows exactly what was sent.
	const b = peer(false, a.doc);
	expect(b.value(ROWS - 1, 1)).toBe(ROWS);
	a.calculation.interactively(() => a.edit.setCellInput(0, 0, 0, '2'));
	a.calculation.interactively(() => a.edit.setCellInput(0, 0, 3, `=B${ROWS}`));
	expect(a.calculation.progress()).toBeDefined();
	send(a.doc, b.doc);
	a.calculation.finish();
	send(a.doc, b.doc);
	expect(a.value(0, 3)).toBe(ROWS * 2);
	expect(b.value(0, 3)).toBe(ROWS * 2);
});

it('sends nothing more when only values were typed, and undoes one edit at a time', () => {
	const a = peer(true);
	a.calculation.interactively(() => a.edit.setCellInput(0, 0, 0, '2'));
	const sent = Y.encodeStateVector(a.doc);
	a.calculation.finish();
	expect(Y.encodeStateVector(a.doc)).toEqual(sent);
	expect(a.binding.undo()).toBe(true);
	a.calculation.finish();
	expect(a.value(ROWS - 1, 1)).toBe(ROWS);
	expect(a.binding.canUndo()).toBe(false);
});

it('calculates a peer edit in slices that merge with local ones', () => {
	const a = peer(true);
	const b = peer(true, a.doc);
	b.calculation.interactively(() => b.edit.setCellInput(0, 10, 1, '100'));
	a.calculation.interactively(() => a.edit.setCellInput(0, 0, 0, '3'));
	send(a.doc, b.doc);
	send(b.doc, a.doc);
	expect(b.calculation.progress()).toBeDefined();
	a.calculation.finish();
	b.calculation.finish();
	expect(a.value(ROWS - 1, 1)).toBe(100 + 3 * (ROWS - 11));
	expect(b.value(ROWS - 1, 1)).toBe(a.value(ROWS - 1, 1));
	expect(b.value(9, 1)).toBe(30);
});
