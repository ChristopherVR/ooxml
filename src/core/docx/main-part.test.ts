import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from './parse';
import type { Table } from './index';
import { mapStrictPackageParts } from '../opc/strict-markup';
import { expectParagraph } from './test-support/access';
import { NS } from '../xml/index';

describe('the DOCX main document relationship', () => {
	it('maps Strict package namespace attributes using their complete URI', async () => {
		const zip = new JSZip();
		const part = 'word/metadata.xml';
		const strict = 'http://purl.oclc.org/ooxml/descriptions/base';
		const transitional = 'http://descriptions.openxmlformats.org/description/base';
		const unknown = `https://example.test/${strict}`;
		const xml = (uri: string) =>
			`<root xmlns:d="${uri}" xmlns:other="${unknown}"><item href="${strict}">${strict}</item></root>`;
		zip.file(part, xml(strict));

		await mapStrictPackageParts(zip, 'word/document.xml', 'read');
		expect(await zip.file(part)?.async('string')).toBe(xml(transitional));
		await mapStrictPackageParts(zip, 'word/document.xml', 'write');
		expect(await zip.file(part)?.async('string')).toBe(xml(strict));
	});

	it('uses the related main part and round-trips edits without renaming its stories or settings', async () => {
		const zip = new JSZip();
		zip.file(
			'_rels/.rels',
			`<Relationships xmlns="${NS.rels}"><Relationship Id="rMain" Type="${NS.r}/officeDocument" Target="/trial.xml"/></Relationships>`,
		);
		zip.file(
			'trial.xml',
			`<w:document xmlns:w="${NS.w}" xmlns:r="${NS.r}"><w:body><w:p><w:r><w:t>Main</w:t></w:r></w:p><w:sectPr><w:footerReference w:type="default" r:id="rFooter"/></w:sectPr></w:body></w:document>`,
		);
		zip.file(
			'_rels/trial.xml.rels',
			`<Relationships xmlns="${NS.rels}"><Relationship Id="rFooter" Type="${NS.r}/footer" Target="parts/feet.xml"/><Relationship Id="rSettings" Type="${NS.r}/settings" Target="parts/preferences.xml"/></Relationships>`,
		);
		zip.file(
			'parts/feet.xml',
			`<w:ftr xmlns:w="${NS.w}"><w:p><w:r><w:t>Foot</w:t></w:r></w:p></w:ftr>`,
		);
		zip.file(
			'parts/preferences.xml',
			`<w:settings xmlns:w="${NS.w}"><w:defaultTabStop w:val="360"/></w:settings>`,
		);
		const decoy = `<w:document xmlns:w="${NS.w}"><w:body><w:p><w:r><w:t>Decoy</w:t></w:r></w:p></w:body></w:document>`;
		zip.file('word/document.xml', decoy);
		const { model, save } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const body = expectParagraph(model.blocks[0]);
		const foot = expectParagraph(model.sections?.[0]?.footers?.default?.blocks[0]);
		expect(body.runs.map((run) => run.text)).toEqual(['Main']);
		expect(foot.runs.map((run) => run.text)).toEqual(['Foot']);
		expect(model.defaultTabStopTwips).toBe(360);
		body.runs[0]!.text = 'Edited main';
		foot.runs[0]!.text = 'Edited footer';
		model.trackChanges = true;
		const bytes = await save();
		const saved = await JSZip.loadAsync(bytes);
		expect(await saved.file('word/document.xml')?.async('string')).toBe(decoy);
		expect(await saved.file('trial.xml')?.async('string')).toContain('Edited main');
		expect(await saved.file('parts/feet.xml')?.async('string')).toContain('Edited footer');
		expect(await saved.file('parts/preferences.xml')?.async('string')).toContain(
			'w:trackRevisions',
		);
		expect(saved.file('word/settings.xml')).toBeNull();
		const reopened = await loadDocx(bytes);
		expect(reopened.model.trackChanges).toBe(true);
		expect(expectParagraph(reopened.model.blocks[0]).runs[0]?.text).toBe('Edited main');
	});

	it('opens Strict OOXML dimensions and preserves Strict namespace URIs and text on save', async () => {
		const zip = new JSZip();
		const w = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
		const r = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
		zip.file(
			'_rels/.rels',
			`<Relationships xmlns="${NS.rels}"><Relationship Id="r1" Type="${r}/officeDocument" Target="word/document.xml"/></Relationships>`,
		);
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${w}"><w:body><w:p><w:r><w:t><![CDATA[${w}]]></w:t></w:r></w:p><w:sectPr><w:pgSz w:w="612pt" w:h="792pt"/><w:pgMar w:left="1in" w:right="1in"/></w:sectPr></w:body></w:document>`,
		);
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		const { model, save } = await loadDocx(bytes);
		expect(model.page).toMatchObject({ width: 816, height: 1056, marginLeft: 96, marginRight: 96 });
		const paragraph = expectParagraph(model.blocks[0]);
		expect(paragraph.runs[0]?.text).toBe(w);
		expect(await save()).toEqual(bytes);
		paragraph.runs.push({ text: ' added' });
		const edited = await save();
		const pack = await JSZip.loadAsync(edited);
		expect(await pack.file('word/document.xml')?.async('string')).toContain(`xmlns:w="${w}"`);
		expect(await pack.file('_rels/.rels')?.async('string')).toContain(`${r}/officeDocument`);
		expect(
			expectParagraph((await loadDocx(edited)).model.blocks[0])
				.runs.map((run) => run.text)
				.join(''),
		).toBe(`${w} added`);
	});

	it('writes a header row that does not repeat as a boolean in Strict OOXML', async () => {
		const zip = new JSZip();
		const w = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${w}"><w:body><w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:sectPr/></w:body></w:document>`,
		);
		const { model, save } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		(model.blocks[0] as Table).rowProperties = [{ header: false }];
		const edited = await save();
		const xml = await (await JSZip.loadAsync(edited)).file('word/document.xml')!.async('string');
		expect(xml).toContain(`xmlns:w="${w}"`);
		expect(xml).toContain('<w:tblHeader w:val="false"/>');
		const reopened = (await loadDocx(edited)).model.blocks[0] as Table;
		expect(reopened.rowProperties).toEqual([{ header: false }]);
	});
});
