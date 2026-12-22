// What a person can still do with a drawing: every shape on a page can be moved, every single shape
// deleted, and every group turned and ungrouped, one command at a time on the same package. What the
// editor refuses on any drawing is left out: deleting a group, and ungrouping one that is turned
// and holds connectors, or that a connector is glued to (docs/visio/parity.md).
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import JSZip from 'jszip';
import { settleDrawnLine } from '../../edit-line-settle';
import * as Y from 'yjs';
import { type VisioEdit, editVsdx, parseVsdx } from '../../index';
import { RoomMemory } from '../memory';
import { repairDrawing } from '../repair';
import { repairConnectors } from '../repair-lines';
import { sharedDrawing } from '../schema';

const ON_ANY_DRAWING =
	/^(?:A rotated or flipped group that holds|A connector is glued to the group itself)/;

/** The commands the drawing refuses, with the reason. `only` limits it to some shapes. */
export async function refusals(
	bytes: Uint8Array,
	only?: (pageId: string, shapeId: string) => boolean,
): Promise<string[]> {
	const out: string[] = [];
	const attempt = async (edit: VisioEdit & { shapeId: string }): Promise<void> => {
		try {
			await editVsdx(bytes, [edit]);
		} catch (error) {
			const reason = error instanceof Error ? error.message : String(error);
			if (ON_ANY_DRAWING.test(reason)) return;
			out.push(`${edit.type} ${edit.shapeId}: ${reason}`);
		}
	};
	for (const page of (await parseVsdx(bytes)).pages)
		for (const shape of page.shapes) {
			if (only && !only(page.id, shape.id)) continue;
			const on = { pageId: page.id, shapeId: shape.id };
			const [a, b, c, d, e, f] = shape.transform;
			const pin = shape.lineEnds
				? {
						x: (shape.lineEnds.begin.x + shape.lineEnds.end.x) / 2,
						y: (shape.lineEnds.begin.y + shape.lineEnds.end.y) / 2,
					}
				: { x: shape.width / 2, y: shape.height / 2 };
			await attempt({
				...on,
				type: 'move-shape',
				x: a * pin.x + c * pin.y + e + 0.375,
				y: b * pin.x + d * pin.y + f + 0.625,
			});
			if (!shape.children.length) {
				await attempt({ ...on, type: 'delete-shape' });
				continue;
			}
			await attempt({ ...on, type: 'rotate-shape', angle: (shape.rotation?.angle ?? 0) + 0.25 });
			await attempt({ ...on, type: 'ungroup-shape' });
		}
	return out;
}

/** The ids of the drawn lines whose length, angle or path does not follow from their ends. */
export async function staleLines(bytes: Uint8Array): Promise<string[]> {
	const zip = await JSZip.loadAsync(bytes);
	const out: string[] = [];
	for (const file of zip.file(/^visio\/pages\/page\d+\.xml$/)) {
		const page = new DOMParser().parseFromString(await file.async('string'), 'text/xml');
		for (const shape of Array.from(page.getElementsByTagName('Shape'))) {
			const before = new XMLSerializer().serializeToString(shape as never);
			settleDrawnLine(shape as unknown as Element);
			if (new XMLSerializer().serializeToString(shape as never) !== before)
				out.push(`${file.name} ${shape.getAttribute('ID')}`);
		}
	}
	return out;
}

/** What the repairs still change in a room, by key: peers that all repair must come to an end. */
export function unsettled(doc: Y.Doc, times = 1): string[] {
	const copy = new Y.Doc();
	Y.applyUpdate(copy, Y.encodeStateAsUpdate(doc));
	const shared = sharedDrawing(copy);
	const memory = new RoomMemory(shared);
	let keys: string[] = [];
	for (let n = 0; n < times; n++)
		copy.transact((transaction) => {
			repairDrawing(shared, memory);
			repairConnectors(shared, memory);
			memory.record(transaction);
			keys = [...transaction.changed.values()].flatMap((names) => [...names].map(String));
		});
	copy.destroy();
	return keys;
}
