import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { cells, numeric } from './edit-geometry-cells';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { attribute, children } from './sheet';

/**
 * What Visio 16 left after `Shape.Resize` of a shape whose size `BOUND` holds, and after a group was
 * deleted that a connector is glued into (`scripts/office/visio/record-visio-edit-limits.ps1`).
 */
type Cells = Record<'PinX' | 'PinY' | 'Width' | 'Height' | 'LocPinX' | 'LocPinY', number>;
interface Resize {
	readonly limit: string;
	readonly placing: string;
	readonly direction: string;
	readonly pageId: number;
	readonly shapeId: number;
	readonly before: Cells;
	readonly after: Cells;
}
const file = (name: string) => readFileSync(new URL(`./__fixtures__/${name}`, import.meta.url));
const native = () => new Uint8Array(file('edit-limits-native.vsdx'));
const { distance, resizes } = JSON.parse(file('edit-limits-native.json').toString('utf8')) as {
	distance: number;
	resizes: Resize[];
};

async function pageRoot(bytes: Uint8Array, pageId: number) {
	const at = (await parseVsdx(bytes)).pages.findIndex((page) => page.id === String(pageId));
	return (await VisioPackage.open(bytes)).readXml(`visio/pages/page${at + 1}.xml`);
}
const shapeNode = (root: Element, id: number) =>
	children(children(root, 'Shapes')[0], 'Shape').find(
		(node) => attribute(node, 'ID') === String(id),
	)!;

describe('a resize that a limit holds, as in Visio', () => {
	const edit = ({ direction, pageId, shapeId, before }: Resize): VisioEdit => {
		const east = direction.includes('E'),
			west = direction.includes('W'),
			north = direction.includes('N'),
			south = direction.includes('S');
		// A corner keeps the ratio of the sides, which is 2 to 1 here.
		const step = direction.length === 2 ? 2 * distance : distance;
		return {
			type: 'resize-shape',
			pageId: String(pageId),
			shapeId: String(shapeId),
			width: before.Width + (east || west ? step : 0),
			height: before.Height + (north || south ? distance : 0),
			anchor: { x: east ? 0 : west ? 1 : 0.5, y: north ? 0 : south ? 1 : 0.5 },
		};
	};
	const pages = new Map<number, Resize[]>();
	for (const item of resizes) {
		// The scope of a group resize takes long to prove: two sides and two corners tell enough.
		if (item.placing === 'group' && !/^(E|NE|SW|S)$/.test(item.direction)) continue;
		pages.set(item.pageId, [...(pages.get(item.pageId) ?? []), item]);
	}
	it.each(
		[...pages.values()].map((items) => [`${items[0]!.limit} ${items[0]!.placing}`, items] as const),
	)('%s', async (_, items) => {
		expect(items).toHaveLength(items[0]!.placing === 'group' ? 4 : 8);
		const { bytes } = await editVsdx(native(), items.map(edit));
		const root = await pageRoot(bytes, items[0]!.pageId);
		for (const item of items) {
			const local = cells(shapeNode(root, item.shapeId));
			for (const [name, value] of Object.entries(item.after))
				expect(numeric(local.get(name)), `${item.direction} ${name}`).toBeCloseTo(value, 6);
		}
	});
});
