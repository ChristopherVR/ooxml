// The VBA project of Word packages: described on load, kept byte for byte (never run), and
// replaced, added or removed on request through the shared opc/vba transform.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { OTHER_PROJECT, SYNTHETIC_PROJECT } from '../opc/__fixtures__/vba-packages';
import { officePackageExtension } from '../opc/vba';
import { createDocument } from './model';
import { loadDocx } from './parse';
import { saveDocx } from './save';

const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const DOCM = 'application/vnd.ms-word.document.macroEnabled.main+xml';
const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const SIG_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature';

const plainDocx = () => saveDocx(createDocument());

async function unzip(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	return {
		zip,
		text: (name: string) => zip.file(name)!.async('string'),
		bytes: (name: string) => zip.file(name)?.async('uint8array'),
	};
}

/** A .docm saved by the shared transform, then given a project signature by hand. */
async function signedDocm(): Promise<Uint8Array> {
	const docm = await (
		await loadDocx(await plainDocx())
	).save(undefined, undefined, {
		vbaProject: SYNTHETIC_PROJECT,
	});
	const zip = await JSZip.loadAsync(docm);
	zip.file('word/vbaProjectSignature.bin', Uint8Array.of(0x30, 0x82, 1));
	const rels = await zip.file('word/_rels/vbaProject.bin.rels')!.async('string');
	zip.file(
		'word/_rels/vbaProject.bin.rels',
		rels.replace(
			'</Relationships>',
			`<Relationship Id="rId7" Type="${SIG_REL}" Target="vbaProjectSignature.bin"/></Relationships>`,
		),
	);
	const types = await zip.file('[Content_Types].xml')!.async('string');
	zip.file(
		'[Content_Types].xml',
		types.replace(
			'</Types>',
			'<Override PartName="/word/vbaProjectSignature.bin" ContentType="application/vnd.ms-office.vbaProjectSignature"/></Types>',
		),
	);
	return zip.generateAsync({ type: 'uint8array' });
}

describe('docx VBA projects', () => {
	it('adds a project, saving a .docm Word recognises', async () => {
		const loaded = await loadDocx(await plainDocx());
		expect(loaded.vba).toBeUndefined();
		const bytes = await loaded.save(undefined, undefined, { vbaProject: SYNTHETIC_PROJECT });
		expect(await officePackageExtension(bytes)).toBe('docm');
		const saved = await unzip(bytes);
		const types = await saved.text('[Content_Types].xml');
		expect(types).toContain(`<Override PartName="/word/document.xml" ContentType="${DOCM}"/>`);
		expect(types).toContain('application/vnd.ms-office.vbaProject');
		expect(types).toContain('application/vnd.ms-word.vbaData+xml');
		expect(await saved.text('word/_rels/document.xml.rels')).toContain(VBA_REL);
		expect(await saved.text('word/_rels/vbaProject.bin.rels')).toContain('wordVbaData');
		expect(await saved.bytes('word/vbaProject.bin')).toEqual(SYNTHETIC_PROJECT);
		const reloaded = await loadDocx(bytes);
		expect(reloaded.vba).toMatchObject({ hasProject: true, macroEnabled: true, suspicious: false });
		expect(await reloaded.vbaProject?.()).toEqual(SYNTHETIC_PROJECT);
		expect(reloaded.model.warnings).toContain(
			'The document contains VBA macros. They are kept on save and do not run automatically.',
		);
	});

	it('keeps a project and its signature through an edit', async () => {
		const loaded = await loadDocx(await signedDocm());
		expect(loaded.vba).toMatchObject({ hasProject: true, signed: true });
		const edited = {
			...loaded.model,
			blocks: [{ type: 'paragraph' as const, id: 'p9', runs: [{ text: 'Edited' }] }],
		};
		const saved = await unzip(await loaded.save(edited));
		expect(await saved.bytes('word/vbaProject.bin')).toEqual(SYNTHETIC_PROJECT);
		expect(await saved.bytes('word/vbaProjectSignature.bin')).toBeDefined();
		expect(await saved.text('[Content_Types].xml')).toContain(DOCM);
	});

	it('replaces a project and drops its signature, even with an unchanged model', async () => {
		const loaded = await loadDocx(await signedDocm());
		const notices: string[] = [];
		const bytes = await loaded.save(undefined, undefined, {
			vbaProject: OTHER_PROJECT,
			onVbaNotices: (list) => notices.push(...list.map((notice) => notice.code)),
		});
		expect(notices).toEqual(['signatures-removed', 'project-replaced', 'word-vba-data-reset']);
		const saved = await unzip(bytes);
		expect(await saved.bytes('word/vbaProject.bin')).toEqual(OTHER_PROJECT);
		expect(saved.zip.file('word/vbaProjectSignature.bin')).toBeNull();
		expect(await saved.bytes('word/vbaData.xml')).toBeDefined();
		expect((await loadDocx(bytes)).vba).toMatchObject({ signed: false, hasProject: true });
	});

	it('writes the event bindings the caller passes with a replacement project', async () => {
		const loaded = await loadDocx(await signedDocm());
		const data =
			'<wne:vbaSuppData xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"><wne:mcds/></wne:vbaSuppData>';
		const saved = await unzip(
			await loaded.save(undefined, undefined, { vbaProject: OTHER_PROJECT, wordVbaData: data }),
		);
		expect(await saved.text('word/vbaData.xml')).toBe(data);
	});

	it('removes a project, saving a .docx', async () => {
		const loaded = await loadDocx(await signedDocm());
		const bytes = await loaded.save(undefined, undefined, { vbaProject: null });
		expect(await officePackageExtension(bytes)).toBe('docx');
		const saved = await unzip(bytes);
		for (const name of ['word/vbaProject.bin', 'word/vbaData.xml', 'word/vbaProjectSignature.bin'])
			expect(saved.zip.file(name), name).toBeNull();
		const types = await saved.text('[Content_Types].xml');
		expect(types).toContain(DOCX);
		expect(types).not.toContain('vbaData');
		expect(await saved.text('word/_rels/document.xml.rels')).not.toContain('vbaProject');
		expect((await loadDocx(bytes)).vba).toBeUndefined();
	});

	it('reports a project its content type does not declare as suspicious', async () => {
		const zip = await JSZip.loadAsync(await signedDocm());
		const types = await zip.file('[Content_Types].xml')!.async('string');
		zip.file('[Content_Types].xml', types.replace(DOCM, DOCX));
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		expect(loaded.vba).toMatchObject({ hasProject: true, suspicious: true, macroEnabled: false });
		expect(loaded.model.warnings.join(' ')).toContain('does not declare');
		// An edit never makes it runnable: the main part keeps its macro-free type.
		const saved = await unzip(
			await loaded.save({ ...loaded.model, blocks: loaded.model.blocks.slice(0) }),
		);
		expect(await saved.text('[Content_Types].xml')).not.toContain(DOCM);
	});
});
