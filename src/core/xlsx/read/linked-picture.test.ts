import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import { createEditSession, createWorkbook, loadXlsx, pictureAnchorAt, saveXlsx } from '../index';
import { pictureAddress } from './linked-picture';

async function linked(target: string) {
	const book = createWorkbook();
	createEditSession(book).addImage(
		0,
		encodePng(1, 1, Uint8Array.of(1, 2, 3)),
		'image/png',
		pictureAnchorAt({ row: 1, col: 1 }, 80, 40),
		'Logo',
	);
	const zip = await JSZip.loadAsync(await saveXlsx(book));
	const part = 'xl/drawings/drawing1.xml';
	const relsPart = 'xl/drawings/_rels/drawing1.xml.rels';
	const xml = await zip.file(part)!.async('string');
	const rels = await zip.file(relsPart)!.async('string');
	zip.file(part, xml.replace('r:embed=', 'r:link='));
	zip.file(relsPart, rels.replace(/Target="[^"]*"/, `Target="${target}" TargetMode="External"`));
	return zip.generateAsync({ type: 'uint8array' });
}

it('reads the address of a linked picture and keeps the link on save', async () => {
	const url = 'https://pictures.example/logo.png';
	const book = await loadXlsx(await linked(url));
	const drawing = book.sheets[0]!.drawings[0]!;
	expect(drawing).toMatchObject({ kind: 'unsupported', linkedPicture: { url } });
	const session = createEditSession(book);
	session.setCellValue(0, 0, 0, 'edited');
	const again = await loadXlsx(await saveXlsx(book));
	expect(again.sheets[0]!.drawings[0]).toMatchObject({ linkedPicture: { url } });
});

it('offers only web addresses for drawing', async () => {
	const book = await loadXlsx(await linked('file:///C:/logo.png'));
	expect(book.sheets[0]!.drawings[0]).not.toHaveProperty('linkedPicture');
	for (const bad of [
		'https://user:secret@a.example/x.png',
		'http://user@a.example/',
		'javascript:alert(1)',
		'data:image/png;base64,AA',
		'logo.png',
		'http://',
	])
		expect(pictureAddress(bad)).toBeUndefined();
	expect(pictureAddress(`https://a.example/${'x'.repeat(3000)}`)).toBeUndefined();
});
