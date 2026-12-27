// Random sessions of two and three people who draw, format, group, reorder and delete at the same
// time, with updates that come late and out of order: in the end all see and save the same sheet.
import { expect, it } from 'vitest';
import * as Y from 'yjs';
import { createEditSession } from '../edit/session';
import type { DrawingAnchor, Workbook } from '../model';
import type { ShapeNode } from '../model-shapes';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { type Peer, peer, sync } from './test-support/peers';

/** A repeatable sequence of whole numbers below `below`. */
function random(seed: number): (below: number) => number {
	let state = seed * 2654435761 + 1;
	return (below) => {
		state = (state + 0x6d2b79f5) | 0;
		let t = Math.imul(state ^ (state >>> 15), 1 | state);
		t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
		return ((t ^ (t >>> 14)) >>> 0) % below;
	};
}

const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
	),
	(c) => c.charCodeAt(0),
);
const at = (row: number, col: number): DrawingAnchor => ({
	from: { row, col, rowOffset: 0, colOffset: 0 },
	ext: { cx: 900000, cy: 500000 },
});

const view = (shape: ShapeNode): unknown => [
	shape.kind,
	shape.name,
	shape.text?.text,
	shape.fill?.kind === 'solid' ? shape.fill.color.value : undefined,
	shape.rotation ?? 0,
	(shape.children ?? []).map(view),
];
const viewOf = ({ sheets }: Workbook): unknown =>
	sheets.map(({ drawings }) =>
		drawings.map((drawing) => [
			drawing.anchor,
			drawing.kind === 'unsupported' && drawing.shape ? view(drawing.shape) : drawing.kind,
		]),
	);

function act({ edit, room }: Peer, who: number, next: (below: number) => number): void {
	const drawings = edit.workbook.sheets[0]?.drawings ?? [];
	const count = drawings.length;
	const index = count ? next(count) : 0;
	const place = at(next(9), next(6));
	const step = next(count ? 14 : 3);
	if (step === 0) edit.addShape(0, place, { kind: 'preset', preset: 'rect', name: `S${next(99)}` });
	else if (step === 1) edit.addShape(0, place, { kind: 'textBox', text: 'new', name: 'Text' });
	else if (step === 2) edit.addImage(0, PNG, 'image/png', place, 'Pic');
	else if (step === 3) edit.setDrawingAnchor(0, index, place);
	else if (step === 4) edit.formatDrawing(0, index, { kind: 'fill', color: `00${10 + who}FF` });
	else if (step === 5) edit.setTextBoxText(0, index, `text ${who} ${next(99)}`);
	else if (step === 6) edit.rotateDrawing(0, index, 45);
	else if (step === 7) edit.reorderDrawing(0, index, next(2) ? 1 : -1);
	else if (step === 8) edit.deleteDrawing(0, index);
	else if (step === 9) {
		const other = next(count);
		if (other !== index) edit.groupDrawings(0, [index, other], 'Group');
	} else if (step === 10) edit.ungroupDrawing(0, index);
	else if (step === 11) edit.insertRows(0, next(6), 1);
	else if (step === 12) room.undo();
	else room.redo();
}

it.each(Array.from({ length: 24 }, (_, n) => n + 1))('settles session %i', async (seed) => {
	const next = random(seed);
	const book = createWorkbook();
	const start = createEditSession(book);
	start.addShape(0, at(1, 1), { kind: 'preset', preset: 'ellipse', name: 'Oval' });
	start.addShape(0, at(5, 1), { kind: 'textBox', text: 'hello', name: 'Box' });
	const bytes = await saveXlsx(book);
	const peers: Peer[] = [];
	for (let n = 0; n < 2 + (seed % 2); n++)
		peers.push(peer(await loadXlsx(bytes), peers[0], 10 + n * 7 + next(5)));
	sync(...peers);
	const waiting = peers.map((): Uint8Array[] => []);
	const relayed = Symbol('relayed');
	peers.forEach(({ doc }, from) =>
		doc.on('update', (update: Uint8Array, origin: unknown) => {
			if (origin === relayed) return;
			waiting.forEach((queue, to) => {
				if (to !== from) queue.push(update);
			});
		}),
	);
	for (let step = 0; step < 30; step++) {
		const who = next(peers.length);
		act(peers[who]!, who, next);
		for (let n = next(3); n > 0; n--) {
			const to = next(peers.length);
			const [update] = waiting[to]!.splice(next(Math.min(waiting[to]!.length, 3) || 1), 1);
			if (update) Y.applyUpdate(peers[to]!.doc, update, relayed);
		}
	}
	sync(...peers);
	const first = viewOf(peers[0]!.edit.workbook);
	const saved = viewOf(await loadXlsx(await saveXlsx(peers[0]!.edit.workbook)));
	for (const other of peers) {
		expect(other.errors).toEqual([]);
		expect(viewOf(other.edit.workbook)).toEqual(first);
		expect(viewOf(await loadXlsx(await saveXlsx(other.edit.workbook)))).toEqual(saved);
	}
});
