import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from './parse';
import { parseTheme } from './theme';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const THEME = readFileSync(
	new URL('./__fixtures__/word-theme-native.xml', import.meta.url),
	'utf8',
);
const BODY = [
	'<w:p><w:r><w:rPr><w:color w:val="8EAADB" w:themeColor="accent1" w:themeTint="99"/></w:rPr><w:t>A</w:t></w:r></w:p>',
	'<w:p><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="582807" w:themeFill="accent2" w:themeFillShade="56"/></w:pPr><w:r><w:t>B</w:t></w:r></w:p>',
	'<w:p><w:r><w:rPr><w:u w:val="single" w:color="BCCCEA" w:themeColor="accent1" w:themeTint="5B"/></w:rPr><w:t>C</w:t></w:r></w:p>',
	'<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="24" w:space="1" w:color="C45911" w:themeColor="accent2" w:themeShade="BF"/></w:pBdr></w:pPr><w:r><w:t>D</w:t></w:r></w:p>',
].join('');

async function source(): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>',
	);
	zip.file('word/theme/theme1.xml', THEME);
	zip.file(
		'word/styles.xml',
		`<w:styles xmlns:w="${W}"><w:style w:type="character" w:styleId="Accent"><w:name w:val="Accent"/><w:rPr><w:color w:val="8EAADB" w:themeColor="accent1" w:themeTint="99"/></w:rPr></w:style></w:styles>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${BODY}<w:sectPr/></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const partsOf = async (bytes: Uint8Array) => {
	const zip = await JSZip.loadAsync(bytes);
	return Promise.all(
		['word/document.xml', 'word/styles.xml'].map((name) => zip.file(name)!.async('string')),
	);
};

// Word 16 rewrites these caches when Accent 1 becomes 196B24 and Accent 2 0F9ED5 through
// Document.DocumentTheme.ThemeColorScheme and the document is saved.
describe('theme colour caches after a theme change', () => {
	it('rewrites every cached colour as Word does', async () => {
		const loaded = await loadDocx(await source());
		loaded.model.theme = parseTheme(
			THEME.replace(
				/<a:accent1>.*?<\/a:accent1><a:accent2>.*?<\/a:accent2>/,
				'<a:accent1><a:srgbClr val="196B24" /></a:accent1><a:accent2><a:srgbClr val="0F9ED5" /></a:accent2>',
			),
		);
		const [document, styles] = await partsOf(await loaded.save(loaded.model));
		expect(document).toContain('<w:color w:val="47D459" w:themeColor="accent1" w:themeTint="99"/>');
		expect(document).toContain('w:fill="053547" w:themeFill="accent2" w:themeFillShade="56"');
		expect(document).toContain('<w:u w:val="single" w:color="91E59C" w:themeColor="accent1"');
		expect(document).toContain('w:color="0B769F" w:themeColor="accent2" w:themeShade="BF"');
		expect(styles).toContain('<w:color w:val="47D459" w:themeColor="accent1" w:themeTint="99"/>');
	});

	it('leaves the caches alone while the theme colours are unchanged', async () => {
		const original = await source();
		const loaded = await loadDocx(original);
		loaded.model.theme = { ...loaded.model.theme!, name: 'Renamed' };
		const [document] = await partsOf(await loaded.save(loaded.model));
		expect(document).toContain(BODY);
	});
});
