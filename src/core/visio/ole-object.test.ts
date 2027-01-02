import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { convertMetafile, convertMetafileToSvgTree } from 'emf-converter';
import { describe, expect, it, vi } from 'vitest';
import { decodePng } from '../drawingml/raster-decode';
import { WMF } from '../email/test-support/metafiles';
import type { VisioMetafileTreeConverter } from './convert-metafile';
import { editVsdx } from './edit';
import { emf, record } from './emf-admission.test-fixtures';
import { classifyVisioOleEmbedding, readVisioEmbeddedObject } from './ole-object';
import { parseVsdx } from './parser';
import { fixture, relations, shape } from './test-fixtures';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const png = Uint8Array.from(
	Buffer.from(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAABHNCSVQICAgIfAhkiAAAAAFzUkdCAK7OHOkAAAALSURBVAiZY2AAAgAABQABYlUyiAAAAABJRU5ErkJggg==',
		'base64',
	),
);
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const OLE = 'application/vnd.openxmlformats-officedocument.oleObject';

const frame =
	'<Cell N="PinX" V="2"/><Cell N="PinY" V="2"/><Cell N="Width" V="2"/><Cell N="Height" V="1"/>';

async function wordDocument(): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
	);
	zip.file(
		'_rels/.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file(
		'word/document.xml',
		'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body></w:document>',
	);
	return zip.generateAsync({ type: 'uint8array' });
}

interface Options {
	part?: string;
	contentType?: string;
	relType?: string;
	mode?: string;
	bytes?: Uint8Array;
	preview?: { name: string; bytes: Uint8Array } | null;
	showAsIcon?: boolean;
}

async function drawing(options: Options = {}): Promise<Uint8Array> {
	const part = options.part ?? 'Microsoft_Word_Document.docx';
	const data = `<ForeignData ForeignType="Object" ObjectType="33280" ShowAsIcon="${options.showAsIcon ? 1 : 0}" ObjectWidth="2" ObjectHeight="1"><Rel r:id="rId9"/></ForeignData>`;
	const bytes = options.bytes ?? (await wordDocument());
	const preview =
		options.preview === undefined ? { name: 'image1.png', bytes: png } : options.preview;
	return fixture({
		pages: [
			{ id: '0', contents: `<Shapes>${shape('1', frame + data, 'Type="Foreign"')}</Shapes>` },
		],
		edit: (zip) => {
			zip.file(
				'[Content_Types].xml',
				`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="emf" ContentType="image/x-emf"/><Override PartName="/visio/document.xml" ContentType="application/vnd.ms-visio.drawing.main+xml"/><Override PartName="/visio/embeddings/${part}" ContentType="${options.contentType ?? DOCX}"/></Types>`,
			);
			zip.file(
				'visio/pages/_rels/page1.xml.rels',
				relations(
					`<Relationship Id="rId9" Type="${options.relType ?? `${R}/package`}" Target="../embeddings/${part}"${options.mode ? ` TargetMode="${options.mode}"` : ''}/>`,
				),
			);
			zip.file(`visio/embeddings/${part}`, bytes);
			if (preview) {
				zip.file(
					`visio/embeddings/_rels/${part}.rels`,
					relations(
						`<Relationship Id="rId1" Type="${R}/image" Target="../media/${preview.name}"/>`,
					),
				);
				zip.file(`visio/media/${preview.name}`, preview.bytes);
			}
		},
	});
}

const first = async (bytes: Uint8Array) => {
	const model = await parseVsdx(bytes);
	return { model, shape: model.pages[0]!.shapes[0]! };
};
const codes = (model: Awaited<ReturnType<typeof parseVsdx>>) =>
	model.diagnostics.map((note) => note.code);

describe('embedded OLE objects', () => {
	it('draws a form control from its saved picture, and names one without', async () => {
		const control: Options = {
			part: 'activeX1.bin',
			contentType: 'application/vnd.ms-office.activeX',
			relType: 'http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary',
			bytes: new Uint8Array(8),
		};
		const drawn = await first(await drawing(control));
		expect(drawn.shape.image).toBeDefined();
		expect(drawn.shape.oleObject).toMatchObject({ format: 'control', refusal: expect.any(String) });
		const bare = await first(await drawing({ ...control, preview: null }));
		expect(bare.shape.image).toBeUndefined();
		expect(bare.shape.oleObject?.format).toBe('control');
		expect(codes(bare.model)).toContain('ole-object-no-preview');
	});

	it('draws the form controls of a drawing made with Visio, and keeps them on save', async () => {
		const file = new URL('./__fixtures__/form-controls-native.vsdx', import.meta.url);
		const bytes = new Uint8Array(readFileSync(file));
		const { pages, diagnostics } = await parseVsdx(bytes, {
			metafileConverter: convertMetafileToSvgTree,
		});
		expect(pages[0]!.shapes.map(({ name, oleObject }) => [name, oleObject?.format])).toEqual([
			['CheckBox1', 'control'],
			['CommandButton1', 'control'],
		]);
		for (const { image, foreignVector } of pages[0]!.shapes)
			expect(image ?? foreignVector).toBeDefined();
		expect(diagnostics.map(({ code }) => code)).not.toContain('ole-object-no-preview');
		const moved = await editVsdx(bytes, [
			{ type: 'move-shape', pageId: '0', shapeId: pages[0]!.shapes[0]!.id, x: 1, y: 1 },
		]);
		const [before, after] = await Promise.all(
			[bytes, moved.bytes].map((zip) => JSZip.loadAsync(zip)),
		);
		const parts = Object.keys(before!.files).filter((part) => /activeX|media/.test(part));
		expect(parts.length).toBeGreaterThanOrEqual(6);
		for (const part of parts)
			expect(await after!.file(part)?.async('base64')).toBe(
				await before!.file(part)?.async('base64'),
			);
	});

	it('draws an embedded Word document from its saved bitmap preview and offers Open', async () => {
		const { model, shape: object } = await first(await drawing());
		expect(object.oleObject).toEqual({
			part: 'visio/embeddings/Microsoft_Word_Document.docx',
			format: 'docx',
			fileName: 'Microsoft_Word_Document.docx',
			showAsIcon: false,
		});
		expect(object.image).toMatchObject({ mimeType: 'image/png', width: 2, height: 1 });
		expect(codes(model)).not.toContain('unsupported-foreign-object');
	});

	it('keeps the icon view as stored and reads ShowAsIcon', async () => {
		const { shape: object } = await first(await drawing({ showAsIcon: true }));
		expect(object.oleObject?.showAsIcon).toBe(true);
		expect(object.image?.mimeType).toBe('image/png');
	});

	it('inspects an EMF preview through the metafile path without a bitmap', async () => {
		const { model, shape: object } = await first(
			await drawing({ preview: { name: 'image1.emf', bytes: emf([record(43, [0, 0, 90, 90])]) } }),
		);
		expect(object.oleObject?.format).toBe('docx');
		expect(object.image).toBeUndefined();
		// Without a converter the admitted EMF is reported, never claimed as drawn.
		expect(codes(model)).toContain('emf-rendering-disabled');
	});

	it('reports a missing or WMF preview honestly and keeps the object', async () => {
		const missing = await first(await drawing({ preview: null }));
		expect(missing.shape.oleObject?.format).toBe('docx');
		expect(codes(missing.model)).toContain('ole-object-no-preview');
		const wmf = await first(
			await drawing({ preview: { name: 'image1.wmf', bytes: new Uint8Array([1, 2, 3]) } }),
		);
		expect(codes(wmf.model)).toContain('ole-object-wmf-preview');
	});

	const converter: VisioMetafileTreeConverter = Object.assign(
		async () => {
			throw new Error('no vector');
		},
		{
			toPng: async (bytes: Uint8Array, options: object) =>
				(await convertMetafile(bytes, { ...options, format: 'png' }))?.data ?? null,
		},
	);

	it.each([
		['WMF', 'image1.wmf', WMF],
		['EMF without an admitted vector form', 'image1.emf', emf([record(43, [0, 0, 90, 90])])],
	])('draws a saved %s preview with the converter of the host', async (_name, name, bytes) => {
		const source = await drawing({ preview: { name, bytes } });
		const model = await parseVsdx(source, { metafileConverter: converter });
		const object = model.pages[0]!.shapes[0]!;
		expect(object.image).toMatchObject({ mimeType: 'image/png', width: 2, height: 1 });
		expect(decodePng(object.image!.bytes)!.width).toBe(object.image!.pixelWidth);
		expect(codes(model)).toContain('ole-object-preview-pixels');
		expect(codes(model).filter((code) => code.startsWith('emf-') || code.includes('wmf'))).toEqual(
			[],
		);
		// The stored preview is untouched by an edit.
		const edited = await editVsdx(source, [
			{ type: 'move-shape', pageId: '0', shapeId: '1', x: 3, y: 3 },
		]);
		const zip = await JSZip.loadAsync(edited.bytes);
		expect(await zip.file(`visio/media/${name}`)!.async('uint8array')).toEqual(bytes);
	});

	it('shows the file icon for a preview that is not a metafile, fails or runs out of time', async () => {
		const read = async (bytes: Uint8Array, toPng: VisioMetafileTreeConverter['toPng']) => {
			const model = await parseVsdx(await drawing({ preview: { name: 'image1.wmf', bytes } }), {
				metafileConverter: Object.assign(async () => null, { toPng: toPng! }),
			});
			expect(model.pages[0]!.shapes[0]!.image).toBeUndefined();
			expect(codes(model)).toContain('ole-object-wmf-preview');
		};
		const never = vi.fn(async () => null);
		await read(Uint8Array.of(1, 2, 3), never);
		expect(never).not.toHaveBeenCalled();
		await read(WMF, async () => Uint8Array.of(1, 2, 3));
		await read(WMF, async () => {
			throw new DOMException('late', 'TimeoutError');
		});
	});

	it('refuses binary OLE containers and macro-enabled documents with the reason', async () => {
		const bin = await first(
			await drawing({
				part: 'oleObject1.bin',
				contentType: OLE,
				relType: `${R}/oleObject`,
				bytes: new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]),
			}),
		);
		expect(bin.shape.oleObject).toMatchObject({ format: 'ole' });
		expect(bin.shape.oleObject?.refusal).toMatch(/cannot be opened here/);
		expect(bin.shape.image?.mimeType).toBe('image/png');
		const macro = await first(
			await drawing({
				part: 'Doc.docm',
				contentType: 'application/vnd.ms-word.document.macroEnabled.12',
			}),
		);
		expect(macro.shape.oleObject).toMatchObject({ format: 'macro-enabled' });
		expect(macro.shape.oleObject?.refusal).toMatch(/macros/);
	});

	it('never follows linked objects', async () => {
		const { model, shape: object } = await first(await drawing({ mode: 'External' }));
		expect(object.oleObject).toBeUndefined();
		expect(codes(model)).toContain('ole-object-linked');
	});

	it('reads an embedded document back for Open and refuses anything else', async () => {
		const docx = await wordDocument();
		const bytes = await drawing({ bytes: docx });
		const opened = await readVisioEmbeddedObject(
			bytes,
			'visio/embeddings/Microsoft_Word_Document.docx',
		);
		expect(opened).toMatchObject({ fileName: 'Microsoft_Word_Document.docx', format: 'docx' });
		expect(opened.bytes).toEqual(docx);
		const bin = await drawing({
			part: 'oleObject1.bin',
			contentType: OLE,
			relType: `${R}/oleObject`,
			bytes: new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]),
		});
		await expect(readVisioEmbeddedObject(bin, 'visio/embeddings/oleObject1.bin')).rejects.toThrow(
			/cannot be opened here/,
		);
		const fake = await drawing({ bytes: new Uint8Array([1, 2, 3, 4]) });
		await expect(
			readVisioEmbeddedObject(fake, 'visio/embeddings/Microsoft_Word_Document.docx'),
		).rejects.toThrow(/not a valid Office package/);
		await expect(readVisioEmbeddedObject(bytes, 'visio/document.xml')).rejects.toThrow();
	});

	it('keeps the embedding and its preview byte for byte through an unrelated edit', async () => {
		const source = await drawing();
		const before = await JSZip.loadAsync(source);
		const result = await editVsdx(source, [
			{ type: 'move-shape', pageId: '0', shapeId: '1', x: 3, y: 3 },
		]);
		const after = await JSZip.loadAsync(result.bytes);
		for (const name of [
			'visio/embeddings/Microsoft_Word_Document.docx',
			'visio/embeddings/_rels/Microsoft_Word_Document.docx.rels',
			'visio/media/image1.png',
		])
			expect(await after.file(name)!.async('uint8array')).toEqual(
				await before.file(name)!.async('uint8array'),
			);
	});

	it('classifies by content type before the extension', () => {
		expect(classifyVisioOleEmbedding('a.docx', `${R}/package`, undefined)).toBe('docx');
		expect(classifyVisioOleEmbedding('a.docx', `${R}/package`, 'application/zip')).toBe('other');
		expect(classifyVisioOleEmbedding('a.bin', `${R}/oleObject`, 'application/x-other')).toBe('ole');
		expect(
			classifyVisioOleEmbedding(
				'x',
				`${R}/package`,
				'application/vnd.openxmlformats-officedocument.presentationml.presentation',
			),
		).toBe('pptx');
	});
});
