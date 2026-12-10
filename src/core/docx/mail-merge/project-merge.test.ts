import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { NS } from '../../xml/index';
import { documentParagraphs } from '../cell-blocks';
import { mergeFields, projectMerge } from './index';
import { code, complex, paragraph, run, simple, template } from './test-fixture';

const footer = (bytes: Uint8Array) =>
	JSZip.loadAsync(bytes).then((zip) => zip.file('word/footer1.xml')!.async('string'));

it('projects one record over a document from the entry point, keeping fields and unknown results', async () => {
	const loaded = await template(
		paragraph(
			complex(code(' MERGEFIELD FirstName '), '«FirstName»') +
				run(' ') +
				complex(code(' MERGEFIELD Status '), 'Draft'),
		) + '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/></w:sectPr>',
		{
			'word/footer1.xml': `<w:ftr xmlns:w="${NS.w}">${paragraph(simple('MERGEFIELD City', '«City»'))}</w:ftr>`,
			'word/_rels/document.xml.rels': `<Relationships xmlns="${NS.rels}"><Relationship Id="rId1" Type="${NS.r}/footer" Target="footer1.xml"/></Relationships>`,
		},
	);
	const record = { FirstName: 'Ann', City: 'Springfield' };
	const projected = projectMerge(
		loaded.model,
		{ records: [record] },
		0,
		1,
		{ locale: 'en-US' },
		{ keepFields: true, missing: 'keep' },
	);
	const [body] = documentParagraphs(projected.model.blocks);
	expect(body!.runs.map((item) => item.text).join('')).toBe('Ann Draft');
	expect(body!.runs.filter((item) => item.fieldChar === 'begin')).toHaveLength(2);
	expect(projected.issues).toMatchObject([{ code: 'unknown-field', field: 'Status' }]);
	// The footer field stays a field with the sample value, where mergeFields writes the value alone.
	const kept = await footer(await loaded.save(projected.model));
	expect(kept).toMatch(/MERGEFIELD City/);
	expect(kept).toContain('Springfield');
	const merged = await footer(
		await loaded.save((await mergeFields(loaded.model, { values: record })).model),
	);
	expect(merged).not.toMatch(/MERGEFIELD City/);
});
