// Merged workbook snapshots describe their macros from the merged package the save writes, and
// trust a project only when the snapshot the model came from trusted it too.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { OTHER_PROJECT, SYNTHETIC_PROJECT } from '../../opc/__fixtures__/vba-packages';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { mergeWorkbookSnapshots } from './merge-snapshots';
import { relatesType } from '../../test-support/security-corpus/rels';

const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const XLSM = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';

async function edited(bytes: Uint8Array, edit: (zip: JSZip) => unknown) {
	const zip = await JSZip.loadAsync(bytes);
	await edit(zip);
	return zip.generateAsync({ type: 'uint8array' });
}

const replaceIn = async (zip: JSZip, item: string, from: string, to: string) =>
	zip.file(item, (await zip.file(item)!.async('string')).replace(from, to));

async function saved(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	return {
		type: (await zip.file('[Content_Types].xml')!.async('string')).match(
			/PartName="\/xl\/workbook.xml" ContentType="([^"]+)"/,
		)?.[1],
		project: relatesType(await zip.file('xl/_rels/workbook.xml.rels')!.async('string'), VBA_REL),
	};
}

describe('merged workbook snapshots', () => {
	it('take the trust in their macros from the merged package, not the baseline', async () => {
		const base = await saveXlsx(createWorkbook({ sheets: ['Sheet1'] }), {
			vbaProject: SYNTHETIC_PROJECT,
		});
		expect((await loadXlsx(base)).vba?.trusted).toBe(true);
		// The remote snapshot declares no macros but still relates the project: a project that is
		// not macro-enabled is suspicious, so the merge is refused rather than guessing its trust.
		const remote = await edited(base, (zip) => replaceIn(zip, '[Content_Types].xml', XLSM, XLSX));
		const merged = await mergeWorkbookSnapshots(base, base, remote);
		expect(merged).toEqual({
			status: 'unresolved',
			issues: ['The macro relationships could not be reconciled.'],
		});
	});

	it('never make runnable a project neither snapshot declared', async () => {
		const base = await saveXlsx(createWorkbook({ sheets: ['Sheet1'] }));
		// One side declares macros without a project, the other adds a project it does not declare.
		const local = await edited(base, (zip) => replaceIn(zip, '[Content_Types].xml', XLSX, XLSM));
		const remote = await edited(base, async (zip) => {
			zip.file('xl/vbaProject.bin', SYNTHETIC_PROJECT);
			await replaceIn(
				zip,
				'xl/_rels/workbook.xml.rels',
				'</Relationships>',
				`<Relationship Id="rId900" Type="${VBA_REL}" Target="vbaProject.bin"/></Relationships>`,
			);
		});
		// Neither side is a consistent macro package, so no merged package (runnable or not) is made.
		const merged = await mergeWorkbookSnapshots(base, local, remote);
		expect(merged).toEqual({
			status: 'unresolved',
			issues: ['The macro relationships could not be reconciled.'],
		});
	});

	it('carry the project bytes a snapshot changed in a package both declare', async () => {
		const base = await saveXlsx(createWorkbook({ sheets: ['Sheet1'] }), {
			vbaProject: SYNTHETIC_PROJECT,
		});
		const remote = await edited(base, (zip) => {
			zip.file('xl/vbaProject.bin', OTHER_PROJECT);
		});
		const merged = await mergeWorkbookSnapshots(base, base, remote);
		expect(merged.status).toBe('merged');
		if (merged.status !== 'merged') return;
		expect(await saved(merged.bytes)).toEqual({ type: XLSM, project: true });
		const project = await (
			await JSZip.loadAsync(merged.bytes)
		)
			.file('xl/vbaProject.bin')!
			.async('uint8array');
		expect(new Uint8Array(project)).toEqual(OTHER_PROJECT);
		expect((await loadXlsx(merged.bytes)).vba?.trusted).toBe(true);
	});
});
