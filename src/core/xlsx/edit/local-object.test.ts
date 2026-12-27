import { describe, expect, it } from 'vitest';
import { embeddableOfficePackageFormat, openZip, RELATIONSHIP_TYPES } from '../../opc/index';
import { pictureAnchorAt } from '../layout/anchors';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { createEditSession } from './session';

const preview = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/2fkAAAAASUVORK5CYII=',
	),
	(c) => c.charCodeAt(0),
);

function modelBytes(): Uint8Array {
	const json = new TextEncoder().encode('{"asset":{"version":"2.0"}} ');
	const data = new Uint8Array(20 + json.length);
	const header = new DataView(data.buffer);
	header.setUint32(0, 0x46546c67, true);
	header.setUint32(4, 2, true);
	header.setUint32(8, data.length, true);
	header.setUint32(12, json.length, true);
	header.setUint32(16, 0x4e4f534a, true);
	data.set(json, 20);
	return data;
}

describe('local worksheet objects', () => {
	it('stores the editable model, embedded document and matching fallback pictures', async () => {
		const original = createWorkbook();
		const session = createEditSession(original);
		const model = modelBytes();
		const embedded = await saveXlsx(createWorkbook());
		const format = embeddableOfficePackageFormat('xlsx');
		if (!format) throw new Error('Missing XLSX embedding format');
		const modelAnchor = pictureAnchorAt({ row: 2, col: 1 }, 160, 160);
		const objectAnchor = pictureAnchorAt({ row: 10, col: 3 }, 96, 96);
		session.insertLocalObject(0, {
			kind: 'model3d',
			name: 'Model.glb',
			metersPerModelUnit: 20,
			bytes: model,
			preview,
			anchor: modelAnchor,
		});
		session.insertLocalObject(0, {
			kind: 'object',
			name: 'Source.xlsx',
			bytes: embedded,
			preview,
			anchor: objectAnchor,
			format,
		});
		session.undo();
		expect(original.sheets[0]?.drawings.map((drawing) => drawing.kind)).toEqual(['model3d']);
		session.redo();
		const saved = await saveXlsx(original);
		const zip = await openZip(saved, { label: 'Workbook' });
		const contentTypes = await zip.file('[Content_Types].xml')?.async('string');
		expect(contentTypes).toContain('model/gltf.binary');
		const drawing = await zip.file('xl/drawings/drawing1.xml')?.async('string');
		expect(drawing).toContain('<am3d:model3d');
		expect(drawing).toContain('<am3d:meterPerModelUnit n="20000000" d="1000000"/>');
		expect(await zip.file('xl/worksheets/sheet1.xml')?.async('string')).toContain(
			'progId="Excel.Sheet.12"',
		);
		const reopened = await loadXlsx(saved);
		const [modelFrame, objectFrame] = reopened.sheets[0]?.drawings ?? [];
		expect(modelFrame).toMatchObject({ kind: 'model3d', name: 'Model.glb', anchor: modelAnchor });
		expect(objectFrame).toMatchObject({
			kind: 'embeddedObject',
			name: 'Source.xlsx',
			anchor: objectAnchor,
		});
		if (modelFrame?.kind !== 'model3d' || objectFrame?.kind !== 'embeddedObject')
			throw new Error('Local worksheet objects were not read');
		expect(reopened.source?.parts.get(modelFrame.partName)).toEqual(model);
		expect(reopened.source?.parts.get(objectFrame.partName)).toEqual(embedded);
		const second = createEditSession(reopened);
		second.setDrawingAnchor(0, 0, objectAnchor);
		second.deleteDrawing(0, 1);
		const modified = await loadXlsx(await saveXlsx(reopened));
		expect(modified.sheets[0]?.drawings).toHaveLength(1);
		expect(modified.sheets[0]?.drawings[0]?.anchor).toEqual(objectAnchor);
		expect(modified.source?.parts.has(objectFrame.partName)).toBe(false);
		expect(modified.source?.parts.has(objectFrame.previewPartName)).toBe(false);
	});

	it('preserves legacy worksheet objects alongside and after removing a local object', async () => {
		const workbook = createWorkbook();
		const format = embeddableOfficePackageFormat('xlsx');
		if (!format) throw new Error('Missing XLSX embedding format');
		createEditSession(workbook).insertLocalObject(0, {
			kind: 'object',
			name: 'Source.xlsx',
			bytes: await saveXlsx(createWorkbook()),
			format,
			preview,
			anchor: pictureAnchorAt({ row: 0, col: 0 }, 96, 96),
		});
		const sheetPart = 'xl/worksheets/sheet1.xml';
		const relPart = 'xl/worksheets/_rels/sheet1.xml.rels';
		const legacyPart = 'xl/embeddings/legacy.bin';
		const original = await openZip(await saveXlsx(workbook), { label: 'Workbook' });
		const sheetXml = (await original.file(sheetPart)?.async('string')) ?? '';
		const relsXml = (await original.file(relPart)?.async('string')) ?? '';
		const legacyObject =
			'<oleObject progId="Package" shapeId="1025" dvAspect="DVASPECT_ICON" r:id="rIdLegacy"/>';
		const legacyRel = `<Relationship Id="rIdLegacy" Type="${RELATIONSHIP_TYPES.oleObject}" Target="../embeddings/legacy.bin"/>`;
		original.file(sheetPart, sheetXml.replace('</oleObjects>', legacyObject + '</oleObjects>'));
		original.file(relPart, relsXml.replace('</Relationships>', legacyRel + '</Relationships>'));
		original.file(legacyPart, 'Legacy file payload');
		const mixed = await loadXlsx(await original.generateAsync({ type: 'uint8array' }));
		const written = await openZip(await saveXlsx(mixed), { label: 'Workbook' });
		expect(await written.file(sheetPart)?.async('string')).toContain('rIdLegacy');
		expect(await written.file(sheetPart)?.async('string')).toContain('Excel.Sheet.12');
		createEditSession(mixed).deleteDrawing(0, 0);
		const removed = await openZip(await saveXlsx(mixed), { label: 'Workbook' });
		const remaining = await removed.file(sheetPart)?.async('string');
		expect(remaining).toContain('rIdLegacy');
		expect(remaining).not.toContain('Excel.Sheet.12');
		expect(await removed.file(relPart)?.async('string')).toContain(legacyRel);
		expect(await removed.file(legacyPart)?.async('string')).toBe('Legacy file payload');
	});

	it('stores an edited document and its new picture as one undo step', async () => {
		const workbook = createWorkbook();
		const session = createEditSession(workbook);
		const format = embeddableOfficePackageFormat('xlsx');
		if (!format) throw new Error('Missing XLSX embedding format');
		const [before, after] = [Uint8Array.of(1), Uint8Array.of(2)];
		const anchor = pictureAnchorAt({ row: 0, col: 0 }, 448, 200);
		const bytes = await saveXlsx(createWorkbook());
		session.insertLocalObject(0, {
			kind: 'object',
			name: 'Excel Worksheet',
			bytes,
			format,
			preview: before,
			showContent: true,
			anchor,
		});
		const edited = await saveXlsx(createWorkbook({ sheets: ['Edited'] }));
		const wider = pictureAnchorAt({ row: 0, col: 0 }, 512, 200);
		session.replaceEmbeddedObject(0, 0, { bytes: edited, preview: after, anchor: wider });

		const stored = async () => {
			const saved = await loadXlsx(await saveXlsx(workbook));
			const [object] = saved.sheets[0]?.drawings ?? [];
			if (object?.kind !== 'embeddedObject') throw new Error('Missing embedded object');
			const embeddings = [...(saved.source?.parts.keys() ?? [])].filter((part) =>
				part.startsWith('xl/embeddings/'),
			);
			return {
				embeddings: embeddings.length,
				file: saved.source?.parts.get(object.partName),
				picture: saved.source?.parts.get(object.previewPartName),
				anchor: object.anchor,
				showContent: object.showContent,
			};
		};
		const old = { embeddings: 1, file: bytes, picture: before, anchor, showContent: true };
		const next = { ...old, file: edited, picture: after, anchor: wider };
		await expect(stored()).resolves.toEqual(next);
		session.undo();
		await expect(stored()).resolves.toEqual(old);
		session.redo();
		await expect(stored()).resolves.toEqual(next);
		expect(() => session.replaceEmbeddedObject(0, 1, { bytes: edited, preview: after })).toThrow(
			'not an object',
		);
	});

	it('gives an object an id that no note has, also beside a form control', async () => {
		const workbook = createWorkbook();
		const session = createEditSession(workbook);
		const anchor = pictureAnchorAt({ row: 0, col: 0 }, 96, 96);
		workbook.sheets[0]?.drawings.push({
			kind: 'formControl',
			anchor,
			shapeId: 1025,
			controlType: 'button',
			sourceXml:
				'<xdr:twoCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1025" name="Button"/></xdr:nvSpPr></xdr:sp></xdr:twoCellAnchor>',
		});
		const format = embeddableOfficePackageFormat('xlsx');
		if (!format) throw new Error('Missing XLSX embedding format');
		const bytes = await saveXlsx(createWorkbook());
		session.insertLocalObject(0, { kind: 'object', name: 'One', bytes, format, preview, anchor });
		for (const row of [1, 2]) session.setComment(0, { row, col: 1 }, 'Note', 'Ann');
		const saved = (await loadXlsx(await saveXlsx(workbook))).source?.parts;
		const text = (part: string) => new TextDecoder().decode(saved?.get(part));
		const id = /<oleObject [^>]*shapeId="(\d+)"/.exec(text('xl/worksheets/sheet1.xml'))?.[1];
		const notes = text('xl/drawings/vmlDrawing1.vml').match(/(?<=id="_x0000_s)\d+/g);
		expect(id).toBeDefined();
		expect(notes).toHaveLength(2);
		expect(notes).not.toContain(id);
	});

	it('edits, keeps and removes an object as Excel saves it, with its frame and VML shape', async () => {
		const workbook = createWorkbook();
		const format = embeddableOfficePackageFormat('xlsx');
		if (!format) throw new Error('Missing XLSX embedding format');
		const bytes = await saveXlsx(createWorkbook());
		createEditSession(workbook).insertLocalObject(0, {
			kind: 'object',
			name: 'Excel Worksheet',
			bytes,
			format,
			preview,
			showContent: true,
			anchor: pictureAnchorAt({ row: 0, col: 0 }, 96, 96),
		});
		const file = await openZip(await saveXlsx(workbook), { label: 'Workbook' });
		const read = async (part: string) => (await file.file(part)?.async('string')) ?? '';
		const sheetPart = 'xl/worksheets/sheet1.xml';
		const relPart = 'xl/worksheets/_rels/sheet1.xml.rels';
		const drawingPart = 'xl/drawings/drawing1.xml';
		const mc = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
		const anchor = (await read(drawingPart)).match(/<xdr:from>[\s\S]*<\/xdr:to>/)?.[0] ?? '';
		const xml = await read(sheetPart);
		const id = /shapeId="(\d+)"/.exec(xml)?.[1] ?? '';
		file.file(
			sheetPart,
			xml
				.replace(' dvAspect="DVASPECT_CONTENT"', '')
				.replace('defaultSize="0"', 'defaultSize="0" print="0" altText="A &amp; B"')
				.replace(
					/<oleObject .*<\/oleObject>/s,
					(object) =>
						`<mc:AlternateContent ${mc}><mc:Choice Requires="x14">${object}</mc:Choice>` +
						`<mc:Fallback>${object.replace(/<objectPr.*<\/objectPr>/s, '')}</mc:Fallback></mc:AlternateContent>`,
				)
				.replace('<oleObjects', '<legacyDrawing r:id="rIdVml"/><oleObjects'),
		);
		file.file(
			relPart,
			(await read(relPart)).replace(
				'</Relationships>',
				`<Relationship Id="rIdVml" Type="${RELATIONSHIP_TYPES.vmlDrawing}" Target="../drawings/vmlDrawing1.vml"/></Relationships>`,
			),
		);
		file.file(
			drawingPart,
			`<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><mc:AlternateContent ${mc}><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><xdr:twoCellAnchor editAs="oneCell">${anchor}<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="Excel Worksheet" hidden="1"><a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt spid="_x0000_s${id}"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></mc:Choice><mc:Fallback/></mc:AlternateContent></xdr:wsDr>`,
		);
		const vmlPart = 'xl/drawings/vmlDrawing1.vml';
		file.file(
			vmlPart,
			`<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="Excel_x0020_Worksheet" o:spid="_x0000_s${id}"><v:imagedata o:relid="rId1"/><x:ClientData ObjectType="Pict"><x:Anchor>0, 0, 0, 0, 1, 0, 1, 0</x:Anchor></x:ClientData></v:shape></xml>`,
		);
		file.file(
			'xl/drawings/_rels/vmlDrawing1.vml.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.image}" Target="../media/image1.png"/></Relationships>`,
		);
		const excel = await file.generateAsync({ type: 'uint8array' });

		const opened = await loadXlsx(excel);
		const [object] = opened.sheets[0]?.drawings ?? [];
		expect(object).toMatchObject({
			kind: 'embeddedObject',
			name: 'Excel Worksheet',
			showContent: true,
			properties: { print: '0', altText: 'A & B' },
			previewContentType: 'image/png',
		});
		const session = createEditSession(opened);
		const parts = async () => {
			const saved = await loadXlsx(await saveXlsx(opened));
			return {
				objects: saved.sheets[0]?.drawings.map(({ kind }) => kind),
				files: [...(saved.source?.parts.keys() ?? [])].filter((part) =>
					/embeddings|media|vml/.test(part),
				).length,
				sheet: saved.source?.parts.get(sheetPart),
			};
		};
		// The file and the picture; the shape that Excel draws it with is not written again.
		const kept = { objects: ['embeddedObject'], files: 2 };
		const untouched = await parts();
		expect(untouched).toMatchObject(kept);
		expect(new TextDecoder().decode(untouched.sheet)).toContain('print="0" altText="A &amp; B"');
		session.replaceEmbeddedObject(0, 0, { bytes, preview });
		await expect(parts()).resolves.toMatchObject(kept);
		session.deleteDrawing(0, 0);
		await expect(parts()).resolves.toMatchObject({ objects: [], files: 0 });
	});
});
