import type { Relationship } from '../../../opc/relationships';
import { PartGatherer, type PartReader } from '../../../pptx/core/carried/gather';
import type { SecurityCase } from '../case';

const TYPES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
/** It means nothing without the picture it names, so it stays behind when that one does. */
const DRAWING = new TextEncoder().encode(
	'<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
		`<blip xmlns:r="${TYPES}" r:embed="r0"/></c:userShapes>`,
);

export const cases: readonly SecurityCase[] = [
	{
		name: 'a part of a copied element that cannot come along is tried once, not once for every path',
		limits: { ms: 6_000, heapMb: 192 },
		async run() {
			const levels = 14;
			const each = [0, 1, 2];
			let reads = 0;
			const relation = (level: number, at: number): Relationship => ({
				id: `r${at}`,
				type: `${TYPES}/chartUserShapes`,
				target: `/ppt/drawings/drawing${level}-${at}.xml`,
				mode: 'Internal',
			});
			// Every part leads to all three of the next level, and the last ones to one that is missing.
			const file: PartReader = {
				async bytes(part) {
					reads += 1;
					return part.includes(`drawing${levels}-`) ? undefined : DRAWING;
				},
				async relationships(part) {
					const level = Number(/drawing(\d+)-/u.exec(part)?.[1]);
					return new Map(each.map((at) => [`r${at}`, relation(level + 1, at)]));
				},
			};
			const gatherer = new PartGatherer(file, new Map());
			const { id, type } = relation(0, 0);
			const reason = await gatherer.add({ id, type, part: 'ppt/drawings/drawing0-0.xml' });
			return { reason: reason ?? null, parts: gatherer.parts.size, reads };
		},
		expected: { reason: 'part', parts: 0, reads: 43 },
	},
];
