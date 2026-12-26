// What one person removes or undoes while another uses it: every package stays sound (no shape
// without its cells, no reference to a missing part), also beside a peer on a released client.
import { afterEach, describe, expect, it } from 'vitest';
import { type VisioEdit, createVsdx, editVsdx, parseVsdx } from '../index';
import { svgPicture } from '../picture-test-fixtures';
import { type Change, type Link, type LinkedPeer, linkedPeers } from './test-support/linked-peers';
import { addMaster, masterShape } from './test-support/masters';
import { dropMaster, dropPicture, facts, picture } from './test-support/random-edits';

type Room = Awaited<ReturnType<typeof linkedPeers>>;
let room: Room | undefined;
afterEach(() => {
	room?.destroy();
	room = undefined;
});

const rect = (id: string, pageId = '0'): VisioEdit => ({
	type: 'create-rectangle',
	pageId,
	shapeId: id,
	x: Number(id),
	y: 2,
	width: 1,
	height: 1,
});
const image = (id: string, text: string): VisioEdit => ({
	type: 'insert-picture',
	pageId: '0',
	shapeId: id,
	x: 4,
	y: 2,
	width: 1,
	height: 1,
	image: picture(text),
});
const move = (id: string, x: number): VisioEdit => ({
	type: 'move-shape',
	pageId: '0',
	shapeId: id,
	x,
	y: 3,
});
const master =
	(id: string): Change =>
	(zip) =>
		addMaster(zip, { id, unique: `{${id}}`, shapes: masterShape('5', 1) });
/** Puts `shape` on the first page, where its part may have any name. */
const put =
	(shape: string): Change =>
	async (zip) => {
		for (const file of zip.file(/^visio\/pages\/page\d+\.xml$/)) {
			const xml = await file.async('string');
			if (!xml.includes('<Shape ')) continue;
			zip.file(file.name, xml.replace(/<\/Shapes>(?![\s\S]*<\/Shapes>)/, `${shape}</Shapes>`));
			return;
		}
	};

async function open(released: number[] = []): Promise<LinkedPeer[]> {
	const { bytes } = await editVsdx(await createVsdx(), [rect('1'), rect('2'), rect('3')]);
	room = await linkedPeers(2, bytes, new Set(released));
	return room.peers;
}
/** One edit that everyone sees before the next. */
async function edit(peer: LinkedPeer, change: Change): Promise<void> {
	await room!.edit(peer, change);
	await room!.settle();
}
async function undo(peer: LinkedPeer): Promise<boolean> {
	const done = await peer.binding.undo();
	await room!.settle();
	return done;
}
/** What everyone has, after checking that every package is sound and says the same. */
async function everyone() {
	const all = await Promise.all(room!.peers.map((peer) => facts(peer.side.bytes)));
	for (const [i, f] of all.entries()) {
		expect(room!.peers[i]!.errors).toEqual([]);
		expect(f.faults).toEqual([]);
		expect([...f.shapes.keys()].sort()).toEqual([...all[0]!.shapes.keys()].sort());
	}
	return all[0]!;
}
const apartModes: Link[] = ['offline', 'late'];

it('removes a shape whole when its creation is undone after someone restacked it', async () => {
	const [a, b] = (await open()) as [LinkedPeer, LinkedPeer];
	await edit(a, [rect('6')]);
	await edit(b, [{ type: 'reorder-shape', pageId: '0', shapeId: '6', order: 'back' }]);
	expect(await undo(a)).toBe(true);
	expect([...(await everyone()).shapes.keys()].sort()).toEqual(['1', '2', '3']);
	await a.binding.redo();
	await room!.settle();
	expect((await everyone()).shapes.has('6')).toBe(true);
});

describe.each(apartModes)('used while someone else removes it (%s)', (mode) => {
	it('keeps the master', async () => {
		const [a, b] = (await open()) as [LinkedPeer, LinkedPeer];
		await edit(a, master('2'));
		await room!.apart(mode, async () => {
			await room!.edit(a, { bytes: (bytes) => dropMaster(bytes, '2') });
			await room!.edit(b, put('<Shape ID="9" Master="2"><Cell N="PinX" V="2"/></Shape>'));
		});
		const now = await everyone();
		expect(now.shapes.get('9')!.master).toBe('M2');
	});

	it('keeps the master when adding it is undone', async () => {
		const [a, b] = (await open()) as [LinkedPeer, LinkedPeer];
		await edit(a, master('2'));
		await room!.apart(mode, async () => {
			await room!.replay(a, 'undo');
			await room!.edit(b, put('<Shape ID="9" Master="2"><Cell N="PinX" V="2"/></Shape>'));
		});
		expect((await everyone()).shapes.get('9')!.master).toBe('M2');
	});

	it('keeps the picture', async () => {
		const [a, b] = (await open()) as [LinkedPeer, LinkedPeer];
		await edit(a, [image('4', 'one')]);
		const before = (await everyone()).shapes.get('4')!;
		const shape = /<Shape [^>]*ID="4"[\s\S]*?<\/Shape>/;
		await room!.apart(mode, async () => {
			await room!.edit(a, { bytes: (bytes) => dropPicture(bytes, '4') });
			await room!.edit(b, async (zip) => {
				for (const file of zip.file(/^visio\/pages\/page\d+\.xml$/)) {
					const copy = shape.exec(await file.async('string'))?.[0];
					if (copy)
						await (put(copy.replace('ID="4"', 'ID="9"')) as (z: typeof zip) => unknown)(zip);
				}
			});
		});
		const now = await everyone();
		expect(now.shapes.has('4')).toBe(false);
		expect(now.shapes.get('9')!.picture).toBe(before.picture);
	});

	it('shows each person their own picture when two insert one', async () => {
		const [a, b] = (await open()) as [LinkedPeer, LinkedPeer];
		let own: string[] = [];
		await room!.apart(mode, async () => {
			await room!.edit(a, [image('4', 'one')]);
			await room!.edit(b, [image('8', 'two')]);
			const [fa, fb] = [await facts(a.side.bytes), await facts(b.side.bytes)];
			own = [fa.shapes.get('4')!.picture, fb.shapes.get('8')!.picture];
		});
		expect(own[0]).not.toBe(own[1]);
		const { shapes } = await everyone();
		expect([shapes.get('4')!.picture, shapes.get('8')!.picture]).toEqual(own);
	});

	it('never shows the SVG original of someone else when two insert one', async () => {
		const [a, b] = (await open()) as [LinkedPeer, LinkedPeer];
		const drawn = (id: string, colour: string): VisioEdit => ({
			...(image(id, colour) as Extract<VisioEdit, { type: 'insert-picture' }>),
			raster: picture(colour),
			image: svgPicture(`<rect width="2" height="1" fill="${colour}"/>`),
		});
		await room!.apart(mode, async () => {
			await room!.edit(a, [drawn('4', 'red')]);
			await room!.edit(b, [drawn('8', 'blue')]);
		});
		await everyone();
		for (const peer of room!.peers) {
			const { shapes } = (await parseVsdx(peer.side.bytes)).pages[0]!;
			for (const [id, colour] of [
				['4', 'red'],
				['8', 'blue'],
			]) {
				const { mimeType, bytes } = shapes.find((shape) => shape.id === id)!.image!;
				if (mimeType === 'image/png') expect(bytes).toEqual(picture(colour!));
				else expect(new TextDecoder().decode(bytes)).toContain(`fill="${colour}"`);
			}
		}
	});

	it('leaves no empty group when two people group the same shapes', async () => {
		const [a, b] = (await open()) as [LinkedPeer, LinkedPeer];
		const group = (id: string): VisioEdit => ({
			type: 'group-shapes',
			pageId: '0',
			shapeId: id,
			memberIds: ['1', '2'],
		});
		await room!.apart(mode, async () => {
			await room!.edit(a, [group('10')]);
			await room!.edit(b, [group('11')]);
		});
		const { shapes } = await everyone();
		expect([...shapes.values()].filter((s) => s.group)).toHaveLength(1);
		expect(shapes.get('1')!.groups).toEqual(shapes.get('2')!.groups);
		expect(shapes.get('1')!.groups).toHaveLength(1);
	});
});

describe('beside a released client', () => {
	it.each([0, 1])('keeps the list of masters readable (released peer %i)', async (old) => {
		const peers = await open([old]);
		const [a, b] = [peers[1 - old]!, peers[old]!];
		await edit(a, master('2'));
		await undo(a);
		await everyone();
		await edit(b, master('3'));
		expect([...(await everyone()).masters.values()]).toEqual(['M3']);
		await edit(a, put('<Shape ID="9" Master="3"><Cell N="PinX" V="2"/></Shape>'));
		expect((await everyone()).shapes.get('9')!.master).toBe('M3');
	});
});

it("keeps someone's shape on a new page when its first shape is undone", async () => {
	const [a, b] = (await open()) as [LinkedPeer, LinkedPeer];
	await edit(a, [{ type: 'insert-page', pageId: '4', afterPageId: '0', name: 'New' }]);
	await edit(a, [rect('1', '4')]);
	await edit(b, [rect('7', '4')]);
	await undo(a);
	const drawing = await b.side.model();
	expect(drawing.pages[1]!.shapes.map((s) => s.id)).toEqual(['7']);
	await undo(a);
	for (const peer of [a, b])
		expect((await peer.side.model()).pages.map((p) => p.shapes.map((s) => s.id))).toEqual([
			['1', '2', '3'],
			['7'],
		]);
});

it('does not undo an earlier edit when the last one has nothing left to undo', async () => {
	const [a, b] = (await open()) as [LinkedPeer, LinkedPeer];
	await edit(a, [move('1', 9)]);
	await edit(a, [move('2', 8)]);
	await edit(b, [{ type: 'delete-shape', pageId: '0', shapeId: '2' }]);
	await undo(b);
	const before = await everyone();
	expect(await undo(a)).toBe(false);
	expect((await everyone()).shapes).toEqual(before.shapes);
	expect(await undo(a)).toBe(true);
	expect((await everyone()).shapes.get('1')!.pin).not.toBe(before.shapes.get('1')!.pin);
});

/** Rewrites the text of the first page that has shapes. */
const rewrite =
	(change: (xml: string) => string): Extract<Change, (zip: never) => unknown> =>
	async (zip) => {
		for (const file of zip.file(/^visio\/pages\/page\d+\.xml$/)) {
			const xml = await file.async('string');
			if (!xml.includes('<Shape ')) continue;
			const next = change(xml);
			if (next === xml) throw new Error('Nothing changed.');
			zip.file(file.name, next);
			return;
		}
	};
const pageText = async (peer: LinkedPeer): Promise<string> => {
	let text = '';
	await peer.side.patch((zip) =>
		rewrite((xml) => {
			text = xml;
			return `${xml} `;
		})(zip),
	);
	return text;
};

it('keeps a group with text of its own when its last member moves out', async () => {
	const [a, b] = (await open()) as [LinkedPeer, LinkedPeer];
	const member =
		'<Shape ID="21" Type="Shape"><Cell N="PinX" V="1"/><Cell N="Width" V="1"/></Shape>';
	await edit(
		a,
		put(
			`<Shape ID="20" Type="Group"><Cell N="PinX" V="4"/><Cell N="Width" V="2"/><Text>Mine</Text><Shapes>${member}</Shapes></Shape>`,
		),
	);
	await edit(
		b,
		rewrite((xml) => xml.replace(`<Shapes>${member}</Shapes></Shape>`, `</Shape>${member}`)),
	);
	for (const peer of room!.peers)
		expect((await facts(peer.side.bytes)).shapes.has('20')).toBe(true);
	expect(await pageText(a)).toContain('Mine');
});

it('keeps a member of an instance that goes back to its master position and size', async () => {
	const [a, b] = (await open()) as [LinkedPeer, LinkedPeer];
	await edit(a, master('2'));
	const own = '<Cell N="PinX" V="1"/><Cell N="Width" V="1"/>';
	await edit(
		a,
		put(
			`<Shape ID="20" Type="Group" Master="2"><Cell N="PinX" V="4"/><Shapes><Shape ID="21" Type="Shape" MasterShape="5">${own}<Text>Kept</Text></Shape></Shapes></Shape>`,
		),
	);
	await edit(
		b,
		rewrite((xml) => xml.replace(own, '')),
	);
	await edit(a, put('<Shape ID="30"><Cell N="PinX" V="2"/></Shape>'));
	for (const peer of room!.peers)
		expect((await facts(peer.side.bytes)).shapes.has('21')).toBe(true);
});

it('puts back every master still used, however many one step removed', async () => {
	const [a, b] = (await open()) as [LinkedPeer, LinkedPeer];
	const ids = Array.from({ length: 30 }, (_, i) => String(i + 2));
	await edit(a, async (zip) => {
		for (const id of ids)
			await addMaster(zip, { id, unique: `{${id}}`, shapes: masterShape('5', 1) });
	});
	await room!.apart('offline', async () => {
		await room!.replay(a, 'undo');
		await room!.edit(
			b,
			put(
				ids
					.map((id) => `<Shape ID="${+id + 50}" Master="${id}"><Cell N="PinX" V="2"/></Shape>`)
					.join(''),
			),
		);
	});
	expect((await everyone()).masters.size).toBe(30);
});

it('keeps what a collaborator wrote over an edit when that edit is undone', async () => {
	const [a, b] = (await open()) as [LinkedPeer, LinkedPeer];
	await edit(a, [move('1', 7)]);
	await edit(b, [move('1', 9)]);
	await undo(a);
	expect((await everyone()).shapes.get('1')!.pin).toContain('9');
	await undo(b);
	const pin = (await everyone()).shapes.get('1')!.pin;
	expect(pin).not.toContain('9');
});
