// Word macros are trusted only from the document part the loader read when it is the package's
// one main part, and a main content type compares as a media type, so a lower-cased .docm saves.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { SYNTHETIC_PROJECT } from '../opc/__fixtures__/vba-packages';
import { createDocument } from './model';
import { loadDocx } from './parse';
import { saveDocx } from './save';
import { relatesType } from '../test-support/security-corpus/rels';

const DOCM = 'application/vnd.ms-word.document.macroEnabled.main+xml';
const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const OFFICE_DOCUMENT =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';

async function docm(edit: (zip: JSZip) => unknown): Promise<Uint8Array> {
	const plain = await saveDocx(createDocument());
	const bytes = await (
		await loadDocx(plain)
	).save(undefined, undefined, { vbaProject: SYNTHETIC_PROJECT });
	const zip = await JSZip.loadAsync(bytes);
	await edit(zip);
	return zip.generateAsync({ type: 'uint8array' });
}

const replaceIn = async (zip: JSZip, item: string, from: string | RegExp, to: string) =>
	zip.file(item, (await zip.file(item)!.async('string')).replace(from, to));

async function macros(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	return {
		type: (await zip.file('[Content_Types].xml')!.async('string')).match(
			/PartName="\/word\/document.xml" ContentType="([^"]+)"/i,
		)?.[1],
		project: relatesType(await zip.file('word/_rels/document.xml.rels')!.async('string'), VBA_REL),
	};
}

describe('docx VBA main part', () => {
	it('loads, keeps and removes the project of a lower-cased .docm', async () => {
		const lower = await docm((zip) =>
			replaceIn(zip, '[Content_Types].xml', DOCM, DOCM.toLowerCase()),
		);
		const loaded = await loadDocx(lower);
		expect(loaded.vba?.trusted).toBe(true);
		loaded.model.blocks.push(...createDocument().blocks);
		expect((await macros(await loaded.save())).project).toBe(true);
		const removed = await loaded.save(undefined, undefined, { vbaProject: null });
		expect(await macros(removed)).toMatchObject({ project: false });
		expect((await macros(removed)).type).not.toMatch(/macroenabled/i);
	});

	it('never trusts a project when the root relationships do not name one main part', async () => {
		const ambiguous = await docm((zip) =>
			replaceIn(
				zip,
				'_rels/.rels',
				/<Relationship [^>]*relationships\/officeDocument"[^>]*\/>/,
				`<Relationship Id="rId90" Type="${OFFICE_DOCUMENT}" Target="https://example.invalid/d.xml" TargetMode="External"/><Relationship Id="rId91" Type="${OFFICE_DOCUMENT}" Target="word/document.xml"/>`,
			),
		);
		const loaded = await loadDocx(ambiguous);
		expect(loaded.vba).toMatchObject({ hasProject: true, trusted: false });
		expect(loaded.vba?.suspicion).toContain('main-part-mismatch');
		const saved = await loaded.save();
		expect((await macros(saved)).project).toBe(false);
		expect((await JSZip.loadAsync(saved)).file('word/vbaProject.bin')).toBeNull();
	});

	it('saves the part it loaded as the one main part, with no project anywhere', async () => {
		// The root also names word/doc2.xml, a macro-enabled copy relating a project of its own.
		const twoMains = await docm(async (zip) => {
			zip.file('word/doc2.xml', await zip.file('word/document.xml')!.async('uint8array'));
			zip.file('word/proj2.bin', SYNTHETIC_PROJECT);
			zip.file(
				'word/_rels/doc2.xml.rels',
				`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${VBA_REL}" Target="proj2.bin"/></Relationships>`,
			);
			await replaceIn(
				zip,
				'[Content_Types].xml',
				'</Types>',
				`<Override PartName="/word/doc2.xml" ContentType="${DOCM}"/><Override PartName="/word/proj2.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>`,
			);
			await replaceIn(
				zip,
				'_rels/.rels',
				'</Relationships>',
				`<Relationship Id="rId92" Type="${OFFICE_DOCUMENT}" Target="word/doc2.xml"/></Relationships>`,
			);
		});
		const loaded = await loadDocx(twoMains);
		expect(loaded.vba?.suspicion).toContain('main-part-mismatch');
		const zip = await JSZip.loadAsync(await loaded.save());
		const root = await zip.file('_rels/.rels')!.async('string');
		expect(root.match(/relationships\/officeDocument"/g)).toHaveLength(1);
		expect(root).toContain('Target="word/document.xml"');
		expect(zip.file('word/proj2.bin')).toBeNull();
		expect(zip.file('word/vbaProject.bin')).toBeNull();
		expect((await zip.file('[Content_Types].xml')!.async('string')).toLowerCase()).not.toContain(
			'macroenabled',
		);
	});
});
