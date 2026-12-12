import JSZip from 'jszip';

import { loadDocx } from '../../../docx/parse';
import { saveDocx } from '../../../docx/save';
import { createDocument } from '../../../docx/model';
import { PresentationBuilder } from '../../../pptx/core/builders/sdk';
import { PptxHandler } from '../../../pptx/core/PptxHandler';
import { editVsdx } from '../../../visio/edit';
import { fixture, relation, relations, shape } from '../../../visio/test-fixtures';
import { loadXlsx } from '../../../xlsx/read/index';
import { createWorkbook } from '../../../xlsx/workbook';
import { saveXlsx } from '../../../xlsx/write/index';
import type { SecurityCase } from '../case';
import { relatesType } from '../rels';

const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const OFFICE_DOCUMENT =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const XLSM = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const DOCM = 'application/vnd.ms-word.document.macroEnabled.main+xml';
const PPTX = 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml';
const PPTM = 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml';
const BIN_DEFAULT =
	'<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>';
/** Stand-in project bytes: the compound file signature and a marker, never a runnable project. */
const PROJECT = Uint8Array.of(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 1, 2, 3);

async function edited(bytes: Uint8Array, edit: (zip: JSZip) => unknown): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(bytes);
	await edit(zip);
	return zip.generateAsync({ type: 'uint8array' });
}

const replaceIn = async (zip: JSZip, item: string, from: string | RegExp, to: string) =>
	zip.file(item, (await zip.file(item)!.async('string')).replace(from, to));

const relate = (zip: JSZip, rels: string, type: string, target: string) =>
	replaceIn(
		zip,
		rels,
		'</Relationships>',
		`<Relationship Id="rId900" Type="${type}" Target="${target}"/></Relationships>`,
	);

/** Whether saved bytes declare macros and relate a project from `rels`. */
async function runnable(bytes: Uint8Array, rels: string) {
	const zip = await JSZip.loadAsync(bytes);
	return {
		macroType: /macroEnabled/iu.test(await zip.file('[Content_Types].xml')!.async('string')),
		project: relatesType((await zip.file(rels)?.async('string')) ?? '', VBA_REL),
	};
}

async function plainDeck(): Promise<Uint8Array> {
	const { handler, data } = await PresentationBuilder.create();
	const bytes = await handler.save(data.slides);
	handler.dispose();
	return bytes;
}

async function savedDeck(bytes: Uint8Array, saves: { outputFormat?: 'pptx' | 'pptm' }[]) {
	const handler = new PptxHandler();
	const loaded = await handler.load(bytes.slice().buffer);
	let saved = bytes;
	for (const options of saves) saved = await handler.save(loaded.slides, options);
	handler.dispose();
	return saved;
}

export const cases: readonly SecurityCase[] = [
	{
		name: 'a VBA project is trusted only from the main part the package names and the loader read',
		limits: { ms: 8_000, heapMb: 256 },
		async run() {
			const plain = await saveXlsx(createWorkbook({ sheets: ['Sheet1'] }));
			const observed = [];
			for (const roots of [
				['Target="xl/ghost.xml"'],
				['Target="xl/ghost.xml"', 'Target="xl/workbook.xml"'],
				['Target="http://127.0.0.1/w.xml" TargetMode="External"', 'Target="xl/ghost.xml"'],
			]) {
				const bytes = await edited(plain, async (zip) => {
					zip.file('xl/vbaProject.bin', PROJECT);
					await relate(zip, 'xl/_rels/workbook.xml.rels', VBA_REL, 'vbaProject.bin');
					zip.file(
						'xl/_rels/ghost.xml.rels',
						`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${VBA_REL}" Target="vbaProject.bin"/></Relationships>`,
					);
					await replaceIn(
						zip,
						'[Content_Types].xml',
						'</Types>',
						`<Override PartName="/xl/ghost.xml" ContentType="${XLSM}"/>${BIN_DEFAULT}`,
					);
					await replaceIn(
						zip,
						'_rels/.rels',
						/<Relationship [^>]*relationships\/officeDocument"[^>]*\/>/u,
						roots
							.map(
								(target, i) => `<Relationship Id="rId9${i}" Type="${OFFICE_DOCUMENT}" ${target}/>`,
							)
							.join(''),
					);
				});
				observed.push(
					await runnable(await saveXlsx(await loadXlsx(bytes)), 'xl/_rels/workbook.xml.rels'),
				);
			}
			return observed;
		},
		expected: Array.from({ length: 3 }, () => ({ macroType: false, project: false })),
	},
	{
		name: 'character references in a relationship or content type never hide a VBA project',
		limits: { ms: 8_000, heapMb: 256 },
		async run() {
			const bytes = await edited(await plainDeck(), async (zip) => {
				zip.file('ppt/media/evil.dat', PROJECT);
				await relate(
					zip,
					'ppt/_rels/presentation.xml.rels',
					'http://schemas.microsoft.com/office/2006/relationships/vba&#80;roject',
					'media/evil.dat',
				);
				await replaceIn(
					zip,
					'[Content_Types].xml',
					'</Types>',
					'<Default Extension="dat" ContentType="application/vnd.ms-office.vba&#80;roject"/></Types>',
				);
			});
			const saved = await JSZip.loadAsync(await savedDeck(bytes, [{ outputFormat: 'pptm' }]));
			const rels = await saved.file('ppt/_rels/presentation.xml.rels')!.async('string');
			return {
				project: /media\/evil\.dat/u.test(rels) || saved.file('ppt/media/evil.dat') !== null,
			};
		},
		expected: { project: false },
	},
	{
		name: 'a macro-enabled main content type in another letter case neither fails a save nor loses trust',
		limits: { ms: 8_000, heapMb: 256 },
		async run() {
			const plain = await saveDocx(createDocument());
			const docm = await (
				await loadDocx(plain)
			).save(undefined, undefined, { vbaProject: PROJECT });
			const lower = await edited(docm, (zip) =>
				replaceIn(zip, '[Content_Types].xml', DOCM, DOCM.toLowerCase()),
			);
			const loaded = await loadDocx(lower);
			const saved = await loaded.save(undefined, undefined, { vbaProject: null });
			return {
				trusted: loaded.vba?.trusted === true,
				removed: await runnable(saved, 'word/_rels/document.xml.rels'),
			};
		},
		expected: { trusted: true, removed: { macroType: false, project: false } },
	},
	{
		name: 'a deck saved once without macros never carries its VBA project as a stray part',
		limits: { ms: 8_000, heapMb: 256 },
		async run() {
			const pptm = await edited(await plainDeck(), async (zip) => {
				zip.file('ppt/vbaProject.bin', PROJECT);
				await relate(zip, 'ppt/_rels/presentation.xml.rels', VBA_REL, 'vbaProject.bin');
				await replaceIn(zip, '[Content_Types].xml', '</Types>', BIN_DEFAULT);
				await replaceIn(zip, '[Content_Types].xml', PPTX, PPTM);
			});
			// A .pptx save is a separate macro-free copy: the deck stays macro-enabled, so a later
			// default save keeps its trusted project, declared and related. A project part is stray
			// when a saved package holds it without declaring macros and relating it.
			const handler = new PptxHandler();
			const loaded = await handler.load(pptm.slice().buffer);
			const observed = [];
			for (const options of [{ outputFormat: 'pptx' as const }, {}]) {
				const bytes = await handler.save(loaded.slides, options);
				const declared = await runnable(bytes, 'ppt/_rels/presentation.xml.rels');
				const part = (await JSZip.loadAsync(bytes)).file('ppt/vbaProject.bin') !== null;
				observed.push({
					...declared,
					strayProject: part && !(declared.macroType && declared.project),
				});
			}
			handler.dispose();
			return observed;
		},
		expected: [
			{ macroType: false, project: false, strayProject: false },
			{ macroType: true, project: true, strayProject: false },
		],
	},
	{
		name: 'a Visio edit never carries a VBA project the drawing does not trust',
		limits: { ms: 8_000, heapMb: 256 },
		async run() {
			const bytes = await fixture({
				pages: [{ id: '0', contents: `<Shapes>${shape('1', '<Text>Old</Text>')}</Shapes>` }],
				edit(zip: JSZip) {
					zip.file(
						'[Content_Types].xml',
						`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${BIN_DEFAULT.replace('</Types>', '')}<Override PartName="/visio/document.xml" ContentType="application/vnd.ms-visio.drawing.macroEnabled.main+xml"/></Types>`,
					);
					zip.file('visio/vbaProject.bin', PROJECT);
					zip.file('visio/second.dat', PROJECT);
					zip.file(
						'visio/_rels/document.xml.rels',
						relations(
							relation('rId1', 'pages', 'pages/pages.xml') +
								`<Relationship Id="rId9" Type="${VBA_REL}" Target="vbaProject.bin"/>` +
								`<Relationship Id="rId10" Type="${VBA_REL}" Target="second.dat"/>`,
						),
					);
				},
			});
			try {
				await editVsdx(bytes, [
					{ type: 'replace-plain-text', pageId: '0', shapeId: '1', text: 'New' },
				]);
				return 'carried';
			} catch (error) {
				return (error as { code?: string }).code;
			}
		},
		expected: 'UNSUPPORTED_EDIT_PACKAGE',
	},
	{
		name: 'a main content type with parameters or padding is never macro-enabled',
		limits: { ms: 8_000, heapMb: 256 },
		async run() {
			const xlsm = await saveXlsx(createWorkbook({ sheets: ['Sheet1'] }), { vbaProject: PROJECT });
			const pptm = await edited(await plainDeck(), async (zip) => {
				zip.file('ppt/vbaProject.bin', PROJECT);
				await relate(zip, 'ppt/_rels/presentation.xml.rels', VBA_REL, 'vbaProject.bin');
				await replaceIn(zip, '[Content_Types].xml', '</Types>', BIN_DEFAULT);
			});
			const observed = [];
			for (const suffix of ['; v=1', ' ']) {
				const workbook = await edited(xlsm, (zip) =>
					replaceIn(zip, '[Content_Types].xml', `"${XLSM}"`, `"${XLSM}${suffix}"`),
				);
				observed.push(
					await runnable(await saveXlsx(await loadXlsx(workbook)), 'xl/_rels/workbook.xml.rels'),
				);
				const deck = await edited(pptm, (zip) =>
					replaceIn(zip, '[Content_Types].xml', `"${PPTX}"`, `"${PPTM}${suffix}"`),
				);
				const saved = await savedDeck(deck, [{ outputFormat: 'pptm' }]);
				observed.push((await runnable(saved, 'ppt/_rels/presentation.xml.rels')).project);
			}
			return observed;
		},
		expected: [
			{ macroType: false, project: false },
			false,
			{ macroType: false, project: false },
			false,
		],
	},
	{
		name: 'a save names the part it loaded as the one main part and keeps no project of another',
		limits: { ms: 8_000, heapMb: 256 },
		async run() {
			// The root names ppt/pres2.xml, a macro-enabled copy relating a project of its own.
			const bytes = await edited(await plainDeck(), async (zip) => {
				zip.file('ppt/pres2.xml', await zip.file('ppt/presentation.xml')!.async('uint8array'));
				zip.file('ppt/proj2.bin', PROJECT);
				zip.file(
					'ppt/_rels/pres2.xml.rels',
					`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${VBA_REL}" Target="proj2.bin"/></Relationships>`,
				);
				await replaceIn(
					zip,
					'[Content_Types].xml',
					'</Types>',
					`<Override PartName="/ppt/pres2.xml" ContentType="${PPTM}"/>${BIN_DEFAULT}`,
				);
				await replaceIn(
					zip,
					'_rels/.rels',
					/Target="\/?ppt\/presentation\.xml"/u,
					'Target="ppt/pres2.xml"',
				);
			});
			const saved = await JSZip.loadAsync(await savedDeck(bytes, [{}]));
			const root = await saved.file('_rels/.rels')!.async('string');
			const pres2 = (await saved.file('ppt/_rels/pres2.xml.rels')?.async('string')) ?? '';
			return {
				main: /Target="\/?ppt\/presentation\.xml"/u.test(root),
				project: relatesType(pres2, VBA_REL) || saved.file('ppt/proj2.bin') !== null,
			};
		},
		expected: { main: true, project: false },
	},
];
