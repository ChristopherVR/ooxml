import JSZip from 'jszip';

import { planVbaProjectEdit } from '../../../opc/vba-edit';
import { mapPackageReader } from '../../../opc/vba-part';
import { PresentationBuilder } from '../../../pptx/core/builders/sdk';
import { PptxHandler } from '../../../pptx/core/PptxHandler';
import { loadWorkbook } from '../../../xlsx/load/detect';
import { createWorkbook } from '../../../xlsx/workbook';
import { saveXlsx } from '../../../xlsx/write/index';
import type { SecurityCase } from '../case';
import { relatesType } from '../rels';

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

const SHEET_REL = 'http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet';
const INTL_REL = 'http://schemas.microsoft.com/office/2006/relationships/xlIntlMacrosheet';

/**
 * A macro-free workbook with an Auto_Open Excel 4.0 macro sheet (`xl` or `intl`) and a project
 * relationship (`internal`, or `external` to a loopback URL, or `none`), neither declared by its type.
 */
async function smuggleMacroSheet(
	macroSheet: 'xl' | 'intl',
	project: 'internal' | 'external' | 'none',
): Promise<Uint8Array> {
	const plain = await saveXlsx(createWorkbook({ sheets: ['Sheet1'] }));
	const zip = await JSZip.loadAsync(
		project === 'internal' ? await smuggleProject(plain, 'xl/workbook.xml') : plain,
	);
	const intl = macroSheet === 'intl';
	zip.file(
		'xl/macrosheets/sheet1.xml',
		'<xm:macrosheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData><row r="1"><c r="A1" t="str"><f>HALT()</f><v>x</v></c></row></sheetData></xm:macrosheet>',
	);
	const relsPath = 'xl/_rels/workbook.xml.rels';
	const external =
		project === 'external'
			? `<Relationship Id="rId902" Type="${VBA_REL}" Target="http://127.0.0.1/p.bin" TargetMode="External"/>`
			: '';
	zip.file(
		relsPath,
		(await zip.file(relsPath)!.async('string')).replace(
			'</Relationships>',
			`<Relationship Id="rId901" Type="${intl ? INTL_REL : SHEET_REL}" Target="macrosheets/sheet1.xml"/>${external}</Relationships>`,
		),
	);
	zip.file(
		'[Content_Types].xml',
		(await zip.file('[Content_Types].xml')!.async('string')).replace(
			'</Types>',
			`<Override PartName="/xl/macrosheets/sheet1.xml" ContentType="application/vnd.ms-excel.${intl ? 'intlmacrosheet' : 'macrosheet'}+xml"/></Types>`,
		),
	);
	let book = (await zip.file('xl/workbook.xml')!.async('string'))
		.replace('</sheets>', '<sheet name="Macro1" sheetId="9" r:id="rId901"/></sheets>')
		.replace(
			'</sheets>',
			'</sheets><definedNames><definedName name="_xlnm.Auto_Open">Macro1!$A$1</definedName></definedNames>',
		);
	if (!book.includes('xmlns:r='))
		book = book.replace(
			'<workbook ',
			'<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ',
		);
	zip.file('xl/workbook.xml', book);
	return zip.generateAsync({ type: 'uint8array' });
}

/** Whether a saved workbook would let Excel run macros: a macro type, project or macro sheet. */
async function workbookRunnable(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	const types = await zip.file('[Content_Types].xml')!.async('string');
	const rels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
	return {
		macroType: /macroEnabled/u.test(types),
		project: relatesType(rels, VBA_REL),
		macroSheet: /xl(?:Intl)?Macrosheet/u.test(rels) || /macrosheet\+xml/u.test(types),
	};
}

export const cases: readonly SecurityCase[] = [
	{
		name: 'a VBA project relationship a workbook does not declare is never saved, whatever the file name',
		limits: { ms: 8_000, heapMb: 256 },
		async run() {
			// An external relationship alone: no part, so only the parsed relationship shows it.
			const plain = await saveXlsx(createWorkbook({ sheets: ['Sheet1'] }));
			const zip = await JSZip.loadAsync(plain);
			const relsPath = 'xl/_rels/workbook.xml.rels';
			zip.file(
				relsPath,
				(await zip.file(relsPath)!.async('string')).replace(
					'</Relationships>',
					`<Relationship Id="rId900" Type="${VBA_REL}" Target="http://127.0.0.1/p.bin" TargetMode="External"/></Relationships>`,
				),
			);
			const bytes = await zip.generateAsync({ type: 'uint8array' });
			const workbook = await loadWorkbook(bytes, { fileName: 'Book1.xlsm' });
			const { macroType, project } = await workbookRunnable(await saveXlsx(workbook));
			return { macroType, project };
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
			// A part without an extension, typed by an override: nothing in its name says VBA.
			const zip = await JSZip.loadAsync(plain);
			zip.file('ppt/embeddings/macros', PROJECT);
			const relsPath = 'ppt/_rels/presentation.xml.rels';
			zip.file(
				relsPath,
				(await zip.file(relsPath)!.async('string')).replace(
					'</Relationships>',
					`<Relationship Id="rId900" Type="${VBA_REL}" Target="embeddings/macros"/></Relationships>`,
				),
			);
			zip.file(
				'[Content_Types].xml',
				(await zip.file('[Content_Types].xml')!.async('string')).replace(
					'</Types>',
					'<Override PartName="/ppt/embeddings/macros" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
				),
			);
			const reader = new PptxHandler();
			const loaded = await reader.load(
				(await zip.generateAsync({ type: 'uint8array' })).slice().buffer,
			);
			const saved = await JSZip.loadAsync(
				await reader.save(loaded.slides, { outputFormat: 'pptm' }),
			);
			reader.dispose();
			const rels = (await saved.file(relsPath)?.async('string')) ?? '';
			return {
				project: relatesType(rels, VBA_REL) || saved.file('ppt/embeddings/macros') !== null,
			};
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
	{
		name: 'removing an undeclared VBA project never makes an Excel 4.0 macro sheet runnable',
		limits: { ms: 8_000, heapMb: 256 },
		async run() {
			const workbook = await loadWorkbook(await smuggleMacroSheet('xl', 'internal'));
			return workbookRunnable(await saveXlsx(workbook, { vbaProject: null }));
		},
		expected: { macroType: false, project: false, macroSheet: false },
	},
	{
		name: 'an undeclared international macro sheet and external project stay inert, whatever the file name',
		limits: { ms: 8_000, heapMb: 256 },
		async run() {
			const bytes = await smuggleMacroSheet('intl', 'external');
			const workbook = await loadWorkbook(bytes, { fileName: 'Book1.xlsm' });
			return workbookRunnable(await saveXlsx(workbook));
		},
		expected: { macroType: false, project: false, macroSheet: false },
	},
	{
		name: 'an undeclared VBA project under another part name is never saved as runnable',
		limits: { ms: 8_000, heapMb: 256 },
		async run() {
			const { handler, data } = await PresentationBuilder.create();
			const plain = await handler.save(data.slides);
			handler.dispose();
			const zip = await JSZip.loadAsync(plain);
			zip.file('ppt/macros.dat', PROJECT);
			const relsPath = 'ppt/_rels/presentation.xml.rels';
			zip.file(
				relsPath,
				(await zip.file(relsPath)!.async('string')).replace(
					'</Relationships>',
					`<Relationship Id="rId900" Type="${VBA_REL}" Target="macros.dat"/></Relationships>`,
				),
			);
			const reader = new PptxHandler();
			const loaded = await reader.load(
				(await zip.generateAsync({ type: 'uint8array' })).slice().buffer,
			);
			const saved = await JSZip.loadAsync(
				await reader.save(loaded.slides, { outputFormat: 'pptm' }),
			);
			reader.dispose();
			const rels = (await saved.file(relsPath)?.async('string')) ?? '';
			return { project: relatesType(rels, VBA_REL) || saved.file('ppt/macros.dat') !== null };
		},
		expected: { project: false },
	},
	{
		name: 'adding a VBA project never makes an undeclared Excel 4.0 macro sheet runnable',
		limits: { ms: 8_000, heapMb: 256 },
		async run() {
			const workbook = await loadWorkbook(await smuggleMacroSheet('xl', 'none'));
			return workbookRunnable(await saveXlsx(workbook, { vbaProject: PROJECT }));
		},
		expected: { macroType: true, project: true, macroSheet: false },
	},
	{
		name: 'removing thousands of unreferenced VBA project parts takes linear time',
		limits: { ms: 3_000, heapMb: 256 },
		async run() {
			const parts = new Map<string, string>();
			const overrides: string[] = [];
			for (let i = 0; i < 9_000; i++) {
				parts.set(`xl/p${i}/vbaProject.bin`, '');
				overrides.push(
					`<Override PartName="/xl/p${i}/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>`,
				);
			}
			parts.set(
				'[Content_Types].xml',
				`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${overrides.join('')}</Types>`,
			);
			parts.set(
				'_rels/.rels',
				'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
			);
			parts.set('xl/workbook.xml', '<workbook/>');
			const edit = await planVbaProjectEdit(mapPackageReader(parts), null);
			return edit.removes.size;
		},
		expected: 9_000,
	},
];
