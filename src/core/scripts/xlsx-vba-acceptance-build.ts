// Builds the workbooks `xlsx-vba-acceptance.ps1` opens in Excel. Run with bun:
//   bun scripts/xlsx-vba-acceptance-build.ts <output folder> <Excel-saved .xlsm>
// The VBA project is taken from the Excel-saved workbook and put into a plain .xlsx twice: by the
// package transform alone (`setVbaProjectInPackage`) and by `saveXlsx(workbook, { vbaProject })`.
// The project is also taken out of the Excel-saved workbook again. The project is copied as
// bytes; nothing here parses or runs it.
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { setVbaProjectInPackage } from '../opc/vba';
import { loadXlsx } from '../xlsx/read/index';
import { saveXlsx, xlsxSaveExtension } from '../xlsx/write/index';

const [out, source] = process.argv.slice(2);
if (!out || !source)
	throw new Error('usage: bun scripts/xlsx-vba-acceptance-build.ts <output folder> <.xlsm>');
const excelSaved = new Uint8Array(readFileSync(source));
const project = await (
	await JSZip.loadAsync(excelSaved)
)
	.file('xl/vbaProject.bin')
	?.async('uint8array');
if (!project) throw new Error(`${source} has no xl/vbaProject.bin`);
const plain = new Uint8Array(
	readFileSync(join(import.meta.dir, '..', 'xlsx', '__fixtures__', 'excel-features.xlsx')),
);

const transformed = await setVbaProjectInPackage(plain, project);
if (transformed.edit.extension !== 'xlsm') throw new Error('the transform did not give an .xlsm');
writeFileSync(join(out, 'transform-added.xlsm'), transformed.bytes);

const workbook = await loadXlsx(plain);
const options = { vbaProject: project };
const extension = xlsxSaveExtension(workbook, options);
writeFileSync(join(out, `save-added.${extension}`), await saveXlsx(workbook, options));

const removed = await setVbaProjectInPackage(excelSaved, null);
writeFileSync(join(out, `transform-removed.${removed.edit.extension}`), removed.bytes);
console.log(`project ${project.byteLength} bytes; wrote 3 workbooks to ${out}`);
