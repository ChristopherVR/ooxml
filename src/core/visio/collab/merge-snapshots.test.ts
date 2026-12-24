import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createVsdx, editVsdx, parseVsdx } from '../index';
import { mergeDrawingSnapshots } from './merge-snapshots';
import { apply } from './test-support/merge-cases';
import { faultsIn } from './test-support/sound';
import { patchPart } from './test-support/wide-edits';

const rect = (id: string, x: number) =>
	({ type: 'create-rectangle', pageId: '0', shapeId: id, x, y: 2, width: 1, height: 1 }) as const;
const baseline = async () =>
	(await editVsdx(await createVsdx(), [rect('1', 1), rect('2', 3)])).bytes;

describe('saved drawing merge', () => {
	it('combines a move, text and fill changes on one shape from separate saved files', async () => {
		const base = await baseline();
		const local = (
			await editVsdx(base, [{ type: 'move-shape', pageId: '0', shapeId: '1', x: 5, y: 2 }])
		).bytes;
		const remote = (
			await editVsdx(base, [
				{ type: 'replace-plain-text', pageId: '0', shapeId: '1', text: 'Remote text' },
				{ type: 'format-shape', pageId: '0', shapeId: '1', fillColor: '#00FF00' },
			])
		).bytes;
		const result = await mergeDrawingSnapshots(base, local, remote);
		expect(result.status, result.status === 'unresolved' ? result.issues.join(';') : '').toBe(
			'merged',
		);
		if (result.status !== 'merged') return;
		const shape = (await parseVsdx(result.bytes)).pages[0]!.shapes.find((item) => item.id === '1')!;
		expect(shape.transform[4]).toBe(4.5);
		expect(shape.text.plainText.trim()).toBe('Remote text');
		expect(shape.style.fill.toLowerCase()).toBe('#00ff00');
	});
	it('keeps independent new shapes with colliding numeric ids and disjoint deletions', async () => {
		const base = await baseline();
		const local = (
			await editVsdx(base, [{ type: 'delete-shape', pageId: '0', shapeId: '1' }, rect('3', 5)])
		).bytes;
		const remote = (await editVsdx(base, [rect('3', 7)])).bytes;
		const result = await mergeDrawingSnapshots(base, local, remote);
		expect(result.status, result.status === 'unresolved' ? result.issues.join(';') : '').toBe(
			'merged',
		);
		if (result.status !== 'merged') return;
		const shapes = (await parseVsdx(result.bytes)).pages[0]!.shapes;
		expect(shapes).toHaveLength(3);
		expect(new Set(shapes.map((shape) => shape.id)).size).toBe(3);
	});
	it('says nothing about a page that got its first connector while the other person drew', async () => {
		// Visio quotes with ', so both saves write the page around its shapes anew.
		const base = await patchPart(await baseline(), 'visio/pages/page1.xml', (xml) =>
			xml.replace(/(<PageContents\b[^>]*>)/, (tag) => tag.replaceAll('"', "'")),
		);
		const line = {
			type: 'create-line',
			pageId: '0',
			shapeId: '3',
			beginX: 1,
			beginY: 1,
			endX: 3,
			endY: 2,
			connect: { begin: '1', end: '2' },
		} as const;
		const local = (await editVsdx(base, [line])).bytes;
		const remote = (await editVsdx(base, [rect('3', 7)])).bytes;
		const result = await mergeDrawingSnapshots(base, local, remote);
		if (result.status !== 'merged') throw new Error(result.issues.join());
		expect(await faultsIn(result.bytes)).toEqual([]);
		const zip = await JSZip.loadAsync(result.bytes);
		const xml = await zip.file('visio/pages/page1.xml')!.async('string');
		expect([xml.split('<Connect ').length - 1, xml.split('<Shape ').length - 1]).toEqual([2, 4]);
	});
	it('leaves overlapping shape text and delete-versus-edit unresolved', async () => {
		const base = await baseline();
		const text = async (value: string) =>
			(
				await editVsdx(base, [
					{ type: 'replace-plain-text', pageId: '0', shapeId: '1', text: value },
				])
			).bytes;
		expect(
			(await mergeDrawingSnapshots(base, await text('local'), await text('remote'))).status,
		).toBe('unresolved');
		const removed = (await editVsdx(base, [{ type: 'delete-shape', pageId: '0', shapeId: '1' }]))
			.bytes;
		expect((await mergeDrawingSnapshots(base, removed, await text('remote'))).status).toBe(
			'unresolved',
		);
	});
	it('names both labels of a shape, takes the chosen one and keeps other changes', async () => {
		const base = await baseline();
		const local = (
			await editVsdx(base, [
				{ type: 'replace-plain-text', pageId: '0', shapeId: '1', text: 'Mine' },
				{ type: 'move-shape', pageId: '0', shapeId: '2', x: 5, y: 2 },
			])
		).bytes;
		const remote = (
			await editVsdx(base, [
				{ type: 'replace-plain-text', pageId: '0', shapeId: '1', text: 'Theirs' },
			])
		).bytes;
		const asked = await mergeDrawingSnapshots(base, local, remote);
		if (asked.status !== 'unresolved' || !asked.overlaps) throw new Error('Expected overlaps');
		expect(asked.overlaps).toHaveLength(1);
		const [overlap] = asked.overlaps;
		expect(overlap).toMatchObject({ mine: { text: 'Mine' }, theirs: { text: 'Theirs' } });
		expect(overlap!.place.map(({ kind }) => kind)).toEqual(['page', 'shape', 'text']);
		for (const [side, text] of [
			['mine', 'Mine'],
			['theirs', 'Theirs'],
		] as const) {
			const result = await mergeDrawingSnapshots(base, local, remote, {
				choices: { [overlap!.id]: side },
			});
			if (result.status !== 'merged') throw new Error(result.issues.join());
			const { shapes } = (await parseVsdx(result.bytes)).pages[0]!;
			expect(shapes.find(({ id }) => id === '1')!.text.plainText.trim()).toBe(text);
			expect(shapes.find(({ id }) => id === '2')!.transform[4]).toBe(4.5);
		}
	});
	it('lists the label and the place of a shape that both moved and wrote in', async () => {
		const base = await baseline();
		const version = async (text: string, x: number) =>
			(
				await editVsdx(base, [
					{ type: 'replace-plain-text', pageId: '0', shapeId: '1', text },
					{ type: 'move-shape', pageId: '0', shapeId: '1', x, y: 2 },
				])
			).bytes;
		const result = await mergeDrawingSnapshots(
			base,
			await version('Mine', 5),
			await version('Theirs', 6),
		);
		expect(result.status).toBe('unresolved');
		if (result.status === 'merged') return;
		expect(result.overlaps!.map(({ where, mine, theirs }) => [where, mine, theirs])).toEqual([
			[
				'Page Page-1, Sheet.1, position and size',
				{ text: '', details: ['PinX: 5'] },
				{ text: '', details: ['PinX: 6'] },
			],
			['Page Page-1, Sheet.1, text', { text: 'Mine' }, { text: 'Theirs' }],
		]);
	});
	it('preserves independent opaque package changes and local-only window settings', async () => {
		const base = await baseline();
		const patch = async (data: Uint8Array, path: string, value: string) => {
			const zip = await JSZip.loadAsync(data);
			zip.file(path, value);
			return zip.generateAsync({ type: 'uint8array' });
		};
		const local = await patch(base, 'custom/local.bin', 'local opaque');
		const remote = await patch(
			await patch(base, 'custom/remote.bin', 'remote opaque'),
			'visio/windows.xml',
			'<Windows/>',
		);
		const result = await mergeDrawingSnapshots(base, local, remote);
		expect(result.status).toBe('merged');
		if (result.status !== 'merged') return;
		const zip = await JSZip.loadAsync(result.bytes);
		expect(await zip.file('custom/local.bin')!.async('string')).toBe('local opaque');
		expect(await zip.file('custom/remote.bin')!.async('string')).toBe('remote opaque');
		expect(await zip.file('visio/windows.xml')!.async('string')).toBe('<Windows/>');
	});
	it('takes the place of a shape from one version and its label from the other', async () => {
		const base = await baseline();
		const version = (text: string, x: number) =>
			apply(base, [
				{ type: 'replace-plain-text', pageId: '0', shapeId: '1', text },
				{ type: 'move-shape', pageId: '0', shapeId: '1', x, y: 2 },
			]);
		const files = [base, await version('Mine', 5), await version('Theirs', 6)] as const;
		const open = await mergeDrawingSnapshots(...files);
		if (open.status === 'merged') throw new Error('Merged without asking.');
		const [place, text] = open.overlaps!;
		const result = await mergeDrawingSnapshots(...files, {
			choices: { [place!.id]: 'mine', [text!.id]: 'theirs' },
		});
		if (result.status !== 'merged') throw new Error(result.issues.join());
		const [shape] = (await parseVsdx(result.bytes)).pages[0]!.shapes;
		expect(shape!.transform[4]).toBe(4.5);
		expect(shape!.text.plainText.trim()).toBe('Theirs');
		// With one choice missing, the merge asks again for both.
		const half = await mergeDrawingSnapshots(...files, { choices: { [place!.id]: 'mine' } });
		expect(half).toMatchObject({ status: 'unresolved', overlaps: open.overlaps });
	});
	it('lays a connector out again when each version moved one of its shapes', async () => {
		const base = await apply(await baseline(), [
			{
				type: 'create-line',
				pageId: '0',
				shapeId: '3',
				beginX: 1,
				beginY: 2,
				endX: 3,
				endY: 2,
				connect: { begin: '1', end: '2' },
			},
		]);
		const move = (shapeId: string, x: number) =>
			apply(base, [{ type: 'move-shape', pageId: '0', shapeId, x, y: 6 }]);
		const files = [base, await move('1', 2), await move('2', 7)] as const;
		const open = await mergeDrawingSnapshots(...files);
		if (open.status === 'merged') throw new Error('Merged without asking.');
		expect(open.overlaps!.map(({ where }) => where)).toEqual(['Page Page-1, Sheet.3, connection']);
		const both = await apply(files[1], [
			{ type: 'move-shape', pageId: '0', shapeId: '2', x: 7, y: 6 },
		]);
		const ends = async (bytes: Uint8Array) =>
			(await parseVsdx(bytes)).pages[0]!.shapes.find(({ id }) => id === '3')!.lineEnds;
		for (const side of ['mine', 'theirs'] as const) {
			const result = await mergeDrawingSnapshots(...files, {
				choices: { [open.overlaps![0]!.id]: side },
			});
			if (result.status !== 'merged') throw new Error(result.issues.join());
			expect(await ends(result.bytes)).toEqual(await ends(both));
		}
	});
	it('offers shapes, then pages, when there are too many places to choose', async () => {
		const start = await baseline();
		const filled = (count: number, cells: string) => (bytes: Uint8Array) =>
			patchPart(bytes, 'visio/pages/page1.xml', (xml) =>
				xml.replace(
					'</Shapes>',
					`${Array.from({ length: count }, (_, i) => `<Shape ID="${i + 10}" Type="Shape"><Cell N="PinX" V="1"/><Cell N="FillForegnd" V="${cells}"/><Text>${cells}</Text></Shape>`).join('')}</Shapes>`,
				),
			);
		const offered = async (count: number) => {
			const files = [
				await filled(count, '1')(start),
				await filled(count, '2')(start),
				await filled(count, '3')(start),
			] as const;
			const open = await mergeDrawingSnapshots(...files);
			if (open.status === 'merged') throw new Error('Merged without asking.');
			const result = await mergeDrawingSnapshots(...files, {
				choices: Object.fromEntries(open.overlaps!.map(({ id }) => [id, 'mine'])),
			});
			if (result.status !== 'merged') throw new Error(result.issues.join());
			expect(await faultsIn(result.bytes)).toEqual([]);
			return open.overlaps!;
		};
		const shapes = await offered(300);
		expect(shapes).toHaveLength(300);
		expect(shapes[0]!.place.map(({ kind }) => kind)).toEqual(['page', 'shape']);
		const pages = await offered(501);
		expect(pages.map(({ where }) => where)).toEqual(['Page Page-1']);
	}, 60_000);
	it('takes a macro project whole from one version', async () => {
		const base = await withMacros(await baseline(), 'base');
		const files = [base, await withMacros(base, 'mine'), await withMacros(base, 'theirs')] as const;
		const open = await mergeDrawingSnapshots(...files);
		if (open.status === 'merged') throw new Error('Merged without asking.');
		expect(open.overlaps!.map(({ place }) => place)).toEqual([[{ kind: 'macros' }]]);
		for (const side of ['mine', 'theirs'] as const) {
			const result = await mergeDrawingSnapshots(...files, {
				choices: { [open.overlaps![0]!.id]: side },
			});
			if (result.status !== 'merged') throw new Error(result.issues.join());
			const zip = await JSZip.loadAsync(result.bytes);
			expect(await zip.file('visio/vbaProject.bin')!.async('string')).toBe(side);
		}
	});
});

/** The drawing as a .vsdm file with other bytes for its macro project. */
async function withMacros(bytes: Uint8Array, project: string): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(bytes);
	const [types, rels] = ['[Content_Types].xml', 'visio/_rels/document.xml.rels'];
	const text = await zip.file(types)!.async('string');
	if (!text.includes('macroEnabled')) {
		zip.file(
			types,
			text
				.replace('visio.drawing.main+xml', 'visio.drawing.macroEnabled.main+xml')
				.replace(
					'</Types>',
					'<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
				),
		);
		zip.file(
			rels,
			(await zip.file(rels)!.async('string')).replace(
				'</Relationships>',
				'<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>',
			),
		);
	}
	zip.file('visio/vbaProject.bin', project);
	return zip.generateAsync({ type: 'uint8array' });
}
