import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './parse';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const CONTENT_TYPES =
	'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';

async function packageWith(settings: string): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file('[Content_Types].xml', CONTENT_TYPES);
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body><w:p><w:r><w:t>Text</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
	);
	zip.file('word/settings.xml', `<w:settings ${NS}>${settings}</w:settings>`);
	return zip.generateAsync({ type: 'uint8array' });
}
const settingsOf = async (bytes: Uint8Array) =>
	(await (await JSZip.loadAsync(bytes)).file('word/settings.xml')?.async('string')) ?? '';

it('reads, keeps and changes the settings that hide proofing errors', async () => {
	const loaded = await loadDocx(
		await packageWith('<w:hideSpellingErrors/><w:proofState w:spelling="clean"/>'),
	);
	expect(loaded.model.hideSpellingErrors).toBe(true);
	expect(loaded.model.hideGrammaticalErrors).toBeUndefined();
	expect(await settingsOf(await loaded.save(loaded.model))).toContain('<w:hideSpellingErrors/>');

	const { hideSpellingErrors: _hidden, ...rest } = loaded.model;
	const changed = await settingsOf(await loaded.save({ ...rest, hideGrammaticalErrors: true }));
	expect(changed).toMatch(/<w:settings[^>]*><w:hideGrammaticalErrors\/><w:proofState/);
});

it('leaves an explicit off as it is', async () => {
	const loaded = await loadDocx(await packageWith('<w:hideSpellingErrors w:val="0"/>'));
	expect(loaded.model.hideSpellingErrors).toBeUndefined();
	expect(await settingsOf(await loaded.save(loaded.model))).toContain(
		'<w:hideSpellingErrors w:val="0"/>',
	);
});
