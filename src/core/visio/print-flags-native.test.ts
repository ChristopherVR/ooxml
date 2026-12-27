import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import native from './__fixtures__/print-flags-native.json';
import type { VisioDocument, VisioShape } from './model';
import { parseVsdx } from './parser';
import { copySnapshotScene, visioOutputDocument } from './ui';
import { resolveVisioPageVisibility } from './visibility';

const read = () =>
	parseVsdx(
		new Uint8Array(
			readFileSync(new URL('./__fixtures__/print-flags-native.vsdx', import.meta.url)),
		),
	);

/** What the first page paints, under the names of the recording. */
function painted(document: VisioDocument, names: ReadonlyMap<string, string>) {
	const result: Record<string, boolean> = {};
	for (const { shape, hidden } of resolveVisioPageVisibility(document.pages[0]!)) {
		const name = names.get(shape.id);
		if (name) result[name] = !hidden;
	}
	return result;
}

/** The recorded name of each shape: `group`, then `/first` and `/second` for its members. */
function recordedNames(document: VisioDocument) {
	const names = new Map<string, string>();
	for (const shape of document.pages[0]!.shapes) {
		if (!shape.nameU) continue;
		names.set(shape.id, shape.children.length ? `${shape.nameU}/own` : shape.nameU);
		shape.children.forEach((child, index) =>
			names.set(child.id, `${shape.nameU}/${index ? 'second' : 'first'}`),
		);
	}
	return names;
}

it('writes to a picture, to paper and to the screen what Visio does', async () => {
	const document = await read();
	const names = recordedNames(document);
	const before = structuredClone(document);
	const expected = (key: 'svg' | 'picture' | 'print') =>
		Object.fromEntries(Object.entries(native.painted).map(([name, seen]) => [name, seen[key]]));
	// The private copy the print snapshot is made from keeps what the flags need.
	for (const source of [document, copySnapshotScene(document)]) {
		expect(painted(visioOutputDocument(source, [0], 'screen'), names)).toEqual(expected('svg'));
		expect(painted(visioOutputDocument(source, [0], 'picture'), names)).toEqual(
			expected('picture'),
		);
		expect(painted(visioOutputDocument(source, [0], 'print'), names)).toEqual(expected('print'));
	}
	expect(document).toEqual(before);
});

it('prints nothing that is hidden for another or an unknown reason', async () => {
	const document = await read();
	const shape = document.pages[0]!.shapes.find((item) => item.nameU === 'prints')!;
	const printed = () => {
		const output = visioOutputDocument(document, [0], 'print').pages[0]!;
		return !output.shapes.find((item) => item.id === shape.id)!.hidden;
	};
	expect(printed()).toBe(true);
	const saved = shape.visibility!;
	shape.visibility = { ...saved, noShow: true };
	expect(printed()).toBe(false);
	shape.visibility = { ...saved, guide: true };
	expect(printed()).toBe(false);
	const { noShow: _, ...unknown } = saved;
	shape.visibility = unknown;
	expect(printed()).toBe(false);
	delete shape.visibility;
	expect(printed()).toBe(false);
});

it('goes by the layers of each background page and leaves other pages alone', async () => {
	const document = await read();
	const page = document.pages[0]!;
	const only = (name: string): VisioShape[] => [
		structuredClone(page.shapes.find((item) => item.nameU === name)!),
	];
	const layers = page.layers!.map((layer) => ({ ...layer, printable: !layer.printable }));
	document.pages = [
		{ ...page, id: 'front', shapes: only('prints'), backgroundPageId: 'back' },
		{ ...page, id: 'back', shapes: only('prints'), layers, isBackground: true },
		{ ...page, id: 'other', shapes: only('prints') },
	];
	const output = visioOutputDocument(document, [0], 'print');
	expect(output.pages.map((item) => item.shapes[0]!.hidden)).toEqual([false, true, true]);
	expect(output.pages[2]).toBe(document.pages[2]);
	expect(visioOutputDocument(document, [0], 'screen')).toBe(document);
});
