import JSZip from 'jszip';
import { beforeAll, expect, it } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import { createEditSession } from '../edit/session';
import { pictureAnchorAt } from '../layout/anchors';
import type { UnsupportedDrawingObject } from '../model';
import { loadXlsx } from '../read/index';
import { loadSharedDrawings } from '../share/late';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { sharedWorkbook } from './schema';
import { type Peer, peer, sync } from './test-support/peers';

beforeAll(loadSharedDrawings);

const url = 'https://pictures.example/logo.png?a=1&b=2';
const moved = pictureAnchorAt({ row: 8, col: 6 }, 280, 160);
const LINE = '<a:ln w="38100"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>';

/** A workbook with a picture linked at `target`, with a macro, an outline and a crop. */
async function linked(target = url) {
	const book = createWorkbook();
	createEditSession(book).addImage(
		0,
		encodePng(1, 1, Uint8Array.of(1, 2, 3)),
		'image/png',
		pictureAnchorAt({ row: 1, col: 1 }, 80, 40),
		'Logo',
	);
	const zip = await JSZip.loadAsync(await saveXlsx(book));
	const edit = async (part: string, change: (xml: string) => string) =>
		zip.file(part, change(await zip.file(part)!.async('string')));
	await edit('xl/drawings/drawing1.xml', (xml) =>
		xml
			.replace('r:embed=', 'r:link=')
			.replace('<xdr:pic>', '<xdr:pic macro="NeverSend">')
			.replace('<a:stretch', '<a:srcRect l="10000"/><a:stretch')
			.replace('</xdr:spPr>', `${LINE}</xdr:spPr>`),
	);
	await edit('xl/drawings/_rels/drawing1.xml.rels', (xml) =>
		xml.replace(
			/Target="[^"]*"/,
			`Target="${target.replaceAll('&', '&amp;')}" TargetMode="External"`,
		),
	);
	return loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
}

const pictures = (p: Peer) =>
	p.edit.workbook.sheets[0]!.drawings.filter(
		(d): d is UnsupportedDrawingObject => d.kind === 'unsupported',
	);

it('sends the address and the frame of a linked picture, and saves the link again', async () => {
	const a = peer(await linked(), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	const { linkedPicture } = pictures(a)[0]!;
	expect(linkedPicture).toMatchObject({ url, description: 'Logo', crop: expect.anything() });
	expect(pictures(b)[0]?.linkedPicture).toEqual(linkedPicture);
	const shared = sharedWorkbook(a.doc);
	expect(shared.media.size).toBe(0);
	expect(JSON.stringify([...shared.parts.linked.values()])).not.toMatch(/NeverSend|rId/);
	const back = await loadXlsx(await saveXlsx(b.edit.workbook));
	expect(back.sheets[0]!.drawings[0]).toMatchObject({ kind: 'unsupported', linkedPicture });
	expect([...a.errors, ...b.errors, ...a.leftOut, ...b.leftOut]).toEqual([]);
});

it('moves, hides, deletes and restores a linked picture for everybody, keeping its markup', async () => {
	const a = peer(await linked(), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	b.edit.setDrawingAnchor(0, 0, moved);
	b.edit.setDrawingHidden(0, 0, true);
	sync(a, b);
	expect(pictures(a)[0]).toMatchObject({ anchor: moved, hidden: true });
	b.edit.deleteDrawing(0, 0);
	sync(a, b);
	expect(pictures(a)).toHaveLength(0);
	b.room.undo();
	sync(a, b);
	expect(pictures(a)[0]).toMatchObject({ anchor: moved, hidden: true });
	expect(pictures(a)[0]?.sourceXml).toMatch(/macro="NeverSend".*hidden="1".*r:link="rId1"/);
	const back = await loadXlsx(await saveXlsx(a.edit.workbook));
	expect(back.sheets[0]!.drawings[0]).toMatchObject({ hidden: true, linkedPicture: { url } });
	expect([...a.errors, ...b.errors]).toEqual([]);
});

it.each(['see xmlns:xdr= here', 'see r:link= here', "see r:embed='rId1' here", 'see r:id= here'])(
	'shares and saves a picture whose alternative text is "%s"',
	async (text) => {
		const source = await linked();
		const picture = source.sheets[0]!.drawings[0] as UnsupportedDrawingObject;
		picture.sourceXml = picture.sourceXml!.replace(/(<xdr:cNvPr )/, `$1title="${text}" `);
		const a = peer(source, undefined, 1);
		a.edit.setCellValue(0, 0, 0, 'kept');
		const b = peer(createWorkbook(), a, 2);
		b.edit.insertRows(0, 0, 1);
		sync(a, b);
		for (const p of [a, b]) {
			expect(p.edit.workbook.sheets[0]!.rows.get(1)?.get(0)?.value).toBe('kept');
			const back = await loadXlsx(await saveXlsx(p.edit.workbook));
			expect(back.sheets[0]!.drawings[0]).toMatchObject({ linkedPicture: { url } });
			expect([...p.errors, ...p.leftOut]).toEqual([]);
		}
	},
);

it.each([
	['a script', { url: 'javascript:alert(1)' }],
	['a local file', { url: 'file:///C:/logo.png' }],
	['a user name', { url: 'https://user:secret@pictures.example/a.png' }],
	['a long address', { url: `https://pictures.example/${'a'.repeat(3000)}` }],
	['data', { url: 'data:image/png;base64,AA' }],
	['an unknown element', { look: ['spPr', 0, ['script', 0]] }],
	['an unknown attribute', { id: ['cNvPr', { name: 'x', onload: 'x' }] }],
	['a field of its own', { sourceXml: '<a/>' }],
])('leaves out an entry with %s', async (_label, change) => {
	const a = peer(await linked(), undefined, 1);
	const map = sharedWorkbook(a.doc).parts.linked;
	const key = [...map.keys()].find((name) => !name.endsWith('@'))!;
	map.set(key, { ...(map.get(key) as object), ...change });
	const b = peer(createWorkbook(), a, 2);
	expect(pictures(b)).toHaveLength(0);
	expect(b.leftOut).toEqual(['linked.entry']);
});

it('keeps a picture linked to a file on this device here, in its slot', async () => {
	const a = peer(await linked('file:///C:/logo.png'), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	expect(sharedWorkbook(a.doc).parts.linked.size).toBe(0);
	expect(pictures(b)).toHaveLength(0);
	b.edit.setComment(0, { row: 1, col: 2 }, 'Hello', 'Ann');
	sync(a, b);
	expect(pictures(a)).toHaveLength(1);
});

it('adds the linked pictures of a room of an older build once', async () => {
	const old = peer(createWorkbook(), undefined, 9);
	old.room.dispose();
	sharedWorkbook(old.doc).meta.delete('linked');
	const a = peer(await linked(), old, 1);
	const b = peer(await linked(), old, 2);
	sync(a, b);
	for (const p of [a, b, peer(createWorkbook(), a, 7)]) {
		expect(pictures(p)).toHaveLength(1);
		expect(p.room.canUndo()).toBe(false);
		expect([...p.errors, ...p.leftOut]).toEqual([]);
	}
});
