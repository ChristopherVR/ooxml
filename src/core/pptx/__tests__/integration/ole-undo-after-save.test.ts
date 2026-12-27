import JSZip from 'jszip';
import { expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import type { OlePptxElement, PptxElement } from '../../core/types/elements';
import { applyOleSheetCellEdit } from '../../core/utils/ole-edit-api';
import { readOleSheetGrid } from '../../core/utils/ole-sheet-xlsx-editor';
import { shareModel } from '../../core/utils/shared-model';

const MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/** A workbook with `10` in A1. */
async function workbook(): Promise<string> {
	const zip = new JSZip();
	zip.file(
		'xl/workbook.xml',
		'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
	);
	zip.file(
		'xl/_rels/workbook.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
	);
	zip.file(
		'xl/worksheets/sheet1.xml',
		'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData></worksheet>',
	);
	return `data:${MIME};base64,${await zip.generateAsync({ type: 'base64' })}`;
}

async function deck() {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	data.slides.push(createSlide('Blank').build());
	const slide = data.slides[0]!;
	const object: OlePptxElement = {
		id: 'object',
		type: 'ole',
		name: 'Excel Worksheet',
		x: 10,
		y: 10,
		width: 200,
		height: 100,
		oleProgId: 'Excel.Sheet.12',
		oleObjectType: 'excel',
		oleName: 'Excel Worksheet',
		oleFileExtension: 'xlsx',
		oleEmbeddedFileName: 'Excel Worksheet.xlsx',
		oleEmbeddedMimeType: MIME,
		oleEmbeddedData: await workbook(),
	};
	const stored = async (bytes: Uint8Array) => {
		const zip = await JSZip.loadAsync(bytes);
		const parts = zip.file(/^ppt\/embeddings\//u);
		const values = await Promise.all(
			parts.map(async (part) => {
				const grid = await readOleSheetGrid(await part.async('uint8array'));
				return grid?.rows[0]?.cells[0]?.value;
			}),
		);
		return values.toSorted();
	};
	/** Saves the slide with these elements, as an editor's undo history hands them over. */
	const save = async (...elements: PptxElement[]) => {
		slide.elements = elements;
		slide.isDirty = true;
		return stored(await handler.save(data.slides));
	};
	/** Saves it as a shared session does: every save gets the slides anew, without their parts. */
	const saveShared = async (...elements: PptxElement[]) => {
		const room = shareModel({ ...structuredClone(slide), elements, isDirty: true });
		return stored(await handler.save([room], { sharedSession: true }));
	};
	return { object, save, saveShared };
}

it('saves the file of an embedded object again after an undo and a redo', async () => {
	const { object, save } = await deck();
	expect(await save(object)).toEqual(['10']);
	const edited = await applyOleSheetCellEdit(object, { row: 0, col: 0, value: '250' });
	expect(await save(edited)).toEqual(['250']);
	expect(await save(object)).toEqual(['10']);
	expect(await save(edited)).toEqual(['250']);
});

it('gives a copy made before the edit its own file', async () => {
	const { object, save } = await deck();
	await save(object);
	const copy = { ...object, id: 'copy' };
	await save(await applyOleSheetCellEdit(object, { row: 0, col: 0, value: '250' }));
	expect(await save(object, copy)).toEqual(['10', '10']);
});

it('leaves out the file of an object that was deleted, and brings it back with an undo', async () => {
	const { object, save } = await deck();
	await save(object);
	expect(await save()).toEqual([]);
	expect(await save(object)).toEqual(['10']);
});

it('keeps no earlier file of an object that is edited in a shared session', async () => {
	const { object, saveShared } = await deck();
	const fresh = () => structuredClone(object);
	expect(await saveShared(fresh())).toEqual(['10']);
	const edited = await applyOleSheetCellEdit(object, { row: 0, col: 0, value: '250' });
	expect(await saveShared(structuredClone(edited))).toEqual(['250']);
	expect(await saveShared(fresh())).toEqual(['10']);
	expect(await saveShared()).toEqual([]);
});
