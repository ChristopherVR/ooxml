// Builds the files `office-vba-acceptance.ps1` opens in Word, PowerPoint or Visio. Run with bun:
//   bun scripts/office-vba-acceptance-build.ts <word|powerpoint|visio> <output folder> <Office-saved file>
// The VBA project is taken from the file Office saved and put into a plain document twice: by the
// package transform alone (`setVbaProjectInPackage`) and by the product's save with `vbaProject`.
// The project is also taken out of the Office-saved file again. It is copied as bytes; nothing
// here parses or runs it.
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { createDocument } from '../docx/model';
import { loadDocx } from '../docx/parse';
import { saveDocx } from '../docx/save';
import { officePackageExtension, setVbaProjectInPackage } from '../opc/vba';
import { PptxHandler } from '../pptx/index';
import { createVsdx } from '../visio/create-document';
import { editVsdx } from '../visio/edit';

const [product, out, source] = process.argv.slice(2);
const FOLDERS: Record<string, string> = { word: 'word', powerpoint: 'ppt', visio: 'visio' };
const folder = product ? FOLDERS[product] : undefined;
if (!folder || !out || !source)
	throw new Error(
		'usage: bun scripts/office-vba-acceptance-build.ts <word|powerpoint|visio> <output folder> <file>',
	);
const officeSaved = new Uint8Array(readFileSync(source));
const zip = await JSZip.loadAsync(officeSaved);
const project = await zip.file(`${folder}/vbaProject.bin`)?.async('uint8array');
if (!project) throw new Error(`${source} has no ${folder}/vbaProject.bin`);

async function write(name: string, bytes: Uint8Array): Promise<void> {
	const extension = await officePackageExtension(bytes);
	writeFileSync(join(out!, `${name}.${extension}`), bytes);
}

if (product === 'word') {
	// Word's own event bindings for the project; the transform alone writes an empty part instead.
	const wordVbaData = await zip.file('word/vbaData.xml')?.async('string');
	const plain = await saveDocx(createDocument());
	await write('transform-added', (await setVbaProjectInPackage(plain, project)).bytes);
	const loaded = await loadDocx(plain);
	await write(
		'save-added',
		await loaded.save(undefined, undefined, {
			vbaProject: project,
			...(wordVbaData === undefined ? {} : { wordVbaData }),
		}),
	);
} else if (product === 'visio') {
	const plain = await createVsdx();
	await write('transform-added', (await setVbaProjectInPackage(plain, project)).bytes);
	await write('save-added', (await editVsdx(plain, [], { vbaProject: project })).bytes);
} else {
	const plain = new Uint8Array(
		readFileSync(
			join(import.meta.dir, '..', 'pptx', '__tests__', 'fixtures', 'e2e', 'linked-textbox.pptx'),
		),
	);
	await write('transform-added', (await setVbaProjectInPackage(plain, project)).bytes);
	const handler = new PptxHandler();
	const data = await handler.load(plain.slice().buffer);
	await write('save-added', await handler.save(data.slides, { vbaProject: project }));
	handler.dispose();
}
await write('transform-removed', (await setVbaProjectInPackage(officeSaved, null)).bytes);
console.log(`project ${project.byteLength} bytes; wrote 3 files to ${out}`);
