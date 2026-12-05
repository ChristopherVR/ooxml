import JSZip from 'jszip';

import { planVbaProjectEdit } from '../../../opc/vba-edit';
import { mapPackageReader } from '../../../opc/vba-part';
import { PresentationBuilder } from '../../../pptx/core/builders/sdk';
import { PptxHandler } from '../../../pptx/core/PptxHandler';
import { loadWorkbook } from '../../../xlsx/load/detect';
import { createWorkbook } from '../../../xlsx/workbook';
import { saveXlsx } from '../../../xlsx/write/index';
import type { SecurityCase } from '../case';

const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
/** Stand-in project bytes: the compound file signature and a marker, never a runnable project. */
const PROJECT = Uint8Array.of(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 1, 2, 3);

/** Relates a project from `main` while leaving the main content type macro-free. */
async function smuggleProject(bytes: Uint8Array, main: string): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(bytes);
	const folder = main.slice(0, main.lastIndexOf('/') + 1);
	zip.file(`${folder}vbaProject.bin`, PROJECT);
	const relsPath = `${folder}_rels/${main.slice(folder.length)}.rels`;
	const rels = await zip.file(relsPath)!.async('string');
	zip.file(
		relsPath,
		rels.replace(
			'</Relationships>',
			`<Relationship Id="rId900" Type="${VBA_REL}" Target="vbaProject.bin"/></Relationships>`,
		),
	);
	return zip.generateAsync({ type: 'uint8array' });
}

/** Whether saved package bytes would run the project: a related project under a macro type. */
async function runnable(
	bytes: Uint8Array,
	main: string,
): Promise<{ macroType: boolean; project: boolean }> {
	const zip = await JSZip.loadAsync(bytes);
	const types = await zip.file('[Content_Types].xml')!.async('string');
	const folder = main.slice(0, main.lastIndexOf('/') + 1);
	const rels =
		(await zip.file(`${folder}_rels/${main.slice(folder.length)}.rels`)?.async('string')) ?? '';
	return {
		macroType: /macroEnabled/u.test(types),
		project: rels.includes(VBA_REL) && zip.file(`${folder}vbaProject.bin`) !== null,
	};
}

export const cases: readonly SecurityCase[] = [
	{
		name: 'a VBA project a workbook does not declare is never saved as runnable, whatever the file name',
		limits: { ms: 8_000, heapMb: 256 },
		async run() {
			const plain = await saveXlsx(createWorkbook({ sheets: ['Sheet1'] }));
			const bytes = await smuggleProject(plain, 'xl/workbook.xml');
			const workbook = await loadWorkbook(bytes, { fileName: 'Book1.xlsm' });
			return runnable(await saveXlsx(workbook), 'xl/workbook.xml');
		},
		expected: { macroType: false, project: false },
	},
	{
		name: 'a VBA project a presentation does not declare is never saved as runnable, even as .pptm',
		limits: { ms: 8_000, heapMb: 256 },
		async run() {
			const { handler, data } = await PresentationBuilder.create();
			const plain = await handler.save(data.slides);
			handler.dispose();
			const bytes = await smuggleProject(plain, 'ppt/presentation.xml');
			const reader = new PptxHandler();
			const loaded = await reader.load(bytes.slice().buffer);
			const saved = await reader.save(loaded.slides, { outputFormat: 'pptm' });
			reader.dispose();
			const { project } = await runnable(saved, 'ppt/presentation.xml');
			return { project };
		},
		expected: { project: false },
	},
	{
		name: 'a VBA project over the size limit is refused before any part is written',
		limits: { ms: 3_000, heapMb: 128 },
		async run() {
			const parts = new Map<string, string>([
				[
					'[Content_Types].xml',
					'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>',
				],
				[
					'_rels/.rels',
					'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
				],
				['xl/workbook.xml', '<workbook/>'],
			]);
			try {
				await planVbaProjectEdit(mapPackageReader(parts), new Uint8Array(4096), {
					maxProjectBytes: 1024,
				});
				return 'accepted';
			} catch (error) {
				return (error as { code?: string }).code;
			}
		},
		expected: 'project-too-large',
	},
];
