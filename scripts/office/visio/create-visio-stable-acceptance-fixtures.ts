import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import {
	captureVisioClipboard,
	deserializeVisioClipboard,
	serializeVisioClipboard,
} from '../../../src/core/visio/clipboard';
import { createVsdx } from '../../../src/core/visio/create-document';
import { editVsdx } from '../../../src/core/visio/edit';
import { parseVsdx } from '../../../src/core/visio/parser';
import { VisioPackage } from '../../../src/core/visio/package';

const directory = process.argv[2];
if (!directory) throw new Error('Provide an output directory for owned native test files.');
const output = resolve(directory);
await mkdir(output, { recursive: true });

const root = resolve(dirname(fileURLToPath(import.meta.url)), '../../..');
const corpusDir = join(root, 'docs/visio/evidence/reference-corpus');

interface ExpectedShape {
	id: number;
	text: string;
	PinX?: number;
	PinY?: number;
	Width?: number;
	Height?: number;
}
interface AcceptanceCase {
	name: string;
	file: string;
	pageIndex: number;
	expectedShapeCount: number;
	shapes: ExpectedShape[];
}

const cases: AcceptanceCase[] = [];

// 1. Plain-text editing on Visio-authored reference-flat.vsdx (multiline + Unicode + trailing LF)
{
	const source = new Uint8Array(await readFile(join(corpusDir, 'reference-flat.vsdx')));
	const doc = await parseVsdx(source);
	const page = doc.pages[0]!;
	const shape = page.shapes[0]!;
	const newText = 'Updated line 1\nCafé & review\n';
	const edited = await editVsdx(source, [
		{ type: 'replace-plain-text', pageId: page.id, shapeId: shape.id, text: newText },
	]);
	const file = 'plain-text-flat.vsdx';
	await writeFile(join(output, file), edited.bytes);
	cases.push({
		name: 'plain-text-flat',
		file,
		pageIndex: 1,
		expectedShapeCount: page.shapes.length,
		shapes: [{ id: Number(shape.id), text: newText }],
	});
}

// 2. Plain-text editing on Visio-authored reference-corpus.vsdx (with masters, connectors, groups, themes)
//    plus untouched-part preservation (customXml, docProps/custom.xml, unknown opaque part)
{
	const raw = await readFile(join(corpusDir, 'reference-corpus.vsdx'));
	const zip = await JSZip.loadAsync(raw);
	const opaqueBytes = new Uint8Array([0, 1, 2, 255, 42, 99]);
	const customXml = '<?xml version="1.0" encoding="UTF-8"?><customMeta keep="true">ok</customMeta>';
	zip.file('customXml/ooxmlTest.xml', customXml);
	zip.file('custom/opaque.bin', opaqueBytes);
	const ct = await zip.file('[Content_Types].xml')!.async('string');
	zip.file(
		'[Content_Types].xml',
		ct.replace(
			'</Types>',
			'<Default Extension="bin" ContentType="application/octet-stream"/><Override PartName="/customXml/ooxmlTest.xml" ContentType="application/xml"/></Types>',
		),
	);
	const source = await zip.generateAsync({ type: 'uint8array' });

	const doc = await parseVsdx(source);
	const page = doc.pages[0]!;
	const shape = page.shapes[0]!;
	const newText = 'Corpus updated\nSecond line';
	const edited = await editVsdx(source, [
		{ type: 'replace-plain-text', pageId: page.id, shapeId: shape.id, text: newText },
	]);

	// Verify untouched parts survived byte-for-byte in the saved package.
	const beforePkg = await VisioPackage.open(source);
	const afterPkg = await VisioPackage.open(edited.bytes);
	for (const path of beforePkg.paths()) {
		if (!edited.changedParts.includes(path)) {
			const b = await beforePkg.readBytes(path);
			const a = await afterPkg.readBytes(path);
			if (b.length !== a.length || b.some((v, i) => v !== a[i])) {
				throw new Error(`Preservation mismatch on untouched part: ${path}`);
			}
		}
	}

	const file = 'plain-text-corpus-preserved.vsdx';
	await writeFile(join(output, file), edited.bytes);
	cases.push({
		name: 'plain-text-corpus-preserved',
		file,
		pageIndex: 1,
		expectedShapeCount: page.shapes.length,
		shapes: [{ id: Number(shape.id), text: newText }],
	});
}

// 3. Shape clipboard: same-page repeated paste (two pastes with explicit offsets) via OOXML-VISIO-SHAPES/1 wire format
{
	const blank = await createVsdx({ width: 8.5, height: 11 });
	const drawn = await editVsdx(blank, [
		{
			type: 'create-rectangle',
			pageId: '0',
			shapeId: '1',
			x: 2,
			y: 8,
			width: 2,
			height: 1,
			text: 'Clip source',
		},
	]);
	const captured = await captureVisioClipboard(drawn.bytes, '0', ['1']);
	const wire = serializeVisioClipboard(captured);
	const decoded = deserializeVisioClipboard(wire);
	const firstPaste = await editVsdx(drawn.bytes, [
		{
			type: 'paste-shapes',
			pageId: '0',
			clipboard: decoded,
			copies: [{ shapeId: '1', newShapeId: '2' }],
			offsetX: 0.33,
			offsetY: -0.33,
		},
	]);
	const secondPaste = await editVsdx(firstPaste.bytes, [
		{
			type: 'paste-shapes',
			pageId: '0',
			clipboard: decoded,
			copies: [{ shapeId: '1', newShapeId: '3' }],
			offsetX: 0.66,
			offsetY: -0.66,
		},
	]);
	const file = 'clipboard-repeated-paste.vsdx';
	await writeFile(join(output, file), secondPaste.bytes);
	cases.push({
		name: 'clipboard-repeated-paste',
		file,
		pageIndex: 1,
		expectedShapeCount: 3,
		shapes: [
			{ id: 1, text: 'Clip source', PinX: 2, PinY: 8, Width: 2, Height: 1 },
			{ id: 2, text: 'Clip source', PinX: 2.33, PinY: 7.67, Width: 2, Height: 1 },
			{ id: 3, text: 'Clip source', PinX: 2.66, PinY: 7.34, Width: 2, Height: 1 },
		],
	});
}

// 4. Shape clipboard: cross-document paste (capture from doc A, paste into doc B)
{
	const docA = (
		await editVsdx(await createVsdx({ width: 8.5, height: 11 }), [
			{
				type: 'create-rectangle',
				pageId: '0',
				shapeId: '1',
				x: 3,
				y: 6,
				width: 2.5,
				height: 1.25,
				text: 'From Doc A',
			},
		])
	).bytes;
	const docB = (
		await editVsdx(await createVsdx({ width: 8.5, height: 11 }), [
			{
				type: 'create-rectangle',
				pageId: '0',
				shapeId: '1',
				x: 2,
				y: 3,
				width: 2,
				height: 1,
				text: 'Existing B',
			},
		])
	).bytes;
	const wire = serializeVisioClipboard(await captureVisioClipboard(docA, '0', ['1']));
	const decoded = deserializeVisioClipboard(wire);
	const pasted = await editVsdx(docB, [
		{
			type: 'paste-shapes',
			pageId: '0',
			clipboard: decoded,
			copies: [{ shapeId: '1', newShapeId: '2' }],
			offsetX: 0.5,
			offsetY: -0.5,
		},
	]);
	const file = 'clipboard-cross-document.vsdx';
	await writeFile(join(output, file), pasted.bytes);
	cases.push({
		name: 'clipboard-cross-document',
		file,
		pageIndex: 1,
		expectedShapeCount: 2,
		shapes: [
			{ id: 1, text: 'Existing B', PinX: 2, PinY: 3, Width: 2, Height: 1 },
			{ id: 2, text: 'From Doc A', PinX: 3.5, PinY: 5.5, Width: 2.5, Height: 1.25 },
		],
	});
}

// 5. Shape clipboard: scaled-page paste (drawing scale 2:1)
{
	const blank = await createVsdx({ width: 8.5, height: 11 });
	const scaled = await editVsdx(blank, [
		{
			type: 'set-page-setup',
			pageId: '0',
			scale: { page: 1, drawing: 2 },
		},
	]);
	const drawn = await editVsdx(scaled.bytes, [
		{
			type: 'create-rectangle',
			pageId: '0',
			shapeId: '1',
			x: 4,
			y: 6,
			width: 3,
			height: 2,
			text: 'Scaled shape',
		},
	]);
	const wire = serializeVisioClipboard(await captureVisioClipboard(drawn.bytes, '0', ['1']));
	const decoded = deserializeVisioClipboard(wire);
	const pasted = await editVsdx(drawn.bytes, [
		{
			type: 'paste-shapes',
			pageId: '0',
			clipboard: decoded,
			copies: [{ shapeId: '1', newShapeId: '2' }],
			offsetX: 1,
			offsetY: -0.5,
		},
	]);
	const file = 'clipboard-scaled-page.vsdx';
	await writeFile(join(output, file), pasted.bytes);
	cases.push({
		name: 'clipboard-scaled-page',
		file,
		pageIndex: 1,
		expectedShapeCount: 2,
		shapes: [
			{ id: 1, text: 'Scaled shape', PinX: 4, PinY: 6, Width: 3, Height: 2 },
			{ id: 2, text: 'Scaled shape', PinX: 5, PinY: 5.5, Width: 3, Height: 2 },
		],
	});
}

await writeFile(join(output, 'cases.json'), JSON.stringify(cases, null, 2));
console.log(output);
