// Builds the files `vba-model-acceptance.ps1` opens in Excel, Word, PowerPoint and Visio. Run with bun:
//   bun scripts/vba-model-acceptance-build.ts <output folder>
// Each committed fixture (`vba/__fixtures__/vba-*`, saved by the product itself) is read into a
// `VbaProjectModel` and edited the way the VBA editor does: Module1's code replaced, a standard
// module added, the class module renamed and used from the new module. The edited project is
// saved back into the same file.
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { readVbaProject, saveVbaProject, type VbaHostProduct } from '../vba/index';

const [out] = process.argv.slice(2);
if (!out) throw new Error('usage: bun scripts/vba-model-acceptance-build.ts <output folder>');

const FIXTURES: Record<VbaHostProduct, string> = {
	excel: 'vba-excel.xlsm',
	word: 'vba-word.docm',
	powerpoint: 'vba-powerpoint.pptm',
	visio: 'vba-visio.vsdm',
};

const MODULE1 = [
	'Option Explicit',
	'',
	'Public Function Probe() As String',
	'    Probe = "edited " & ChrW(233) & " " & CStr(6 * 7)',
	'End Function',
].join('\r\n');

const ADDED = [
	'Option Explicit',
	'',
	'Public Function Counted() As Long',
	'    Dim c As New Counter',
	'    c.Add 40',
	'    c.Add 2',
	'    Counted = c.Total',
	'End Function',
].join('\r\n');

for (const [host, name] of Object.entries(FIXTURES) as [VbaHostProduct, string][]) {
	const bytes = new Uint8Array(
		readFileSync(join(import.meta.dirname, '../vba/__fixtures__', name)),
	);
	const read = await readVbaProject(bytes, { host });
	if (read.status !== 'ok') throw new Error(`${name}: ${read.status}`);
	const project = read.project;
	project.setModuleCode('Module1', MODULE1);
	project.renameModule('Class1', 'Counter');
	project.addModule('standard', { name: 'Added', code: ADDED });
	const saved = await saveVbaProject(bytes, project);
	const target = join(out, `edited-${name}`);
	writeFileSync(target, saved.bytes);
	console.log(`${target}: ${saved.notices.map((notice) => notice.code).join(', ')}`);
}
