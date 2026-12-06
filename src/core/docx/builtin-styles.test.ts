import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { BUILTIN_STYLE_DEFINITIONS } from './builtin-style-definitions.generated';
import { latentStyleChoices, stylesForApply } from './builtin-styles';
import { loadDocx } from './index';
import { para, wordPackage } from './test-support/styles-numbering-fixture';

const NORMAL =
	'<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>';
const LATENT =
	'<w:latentStyles w:defLockedState="0" w:defUIPriority="99" w:defSemiHidden="0" w:defUnhideWhenUsed="0" w:defQFormat="0" w:count="376">' +
	'<w:lsdException w:name="heading 1" w:uiPriority="9" w:qFormat="1"/>' +
	'<w:lsdException w:name="heading 2" w:semiHidden="1" w:uiPriority="9" w:unhideWhenUsed="1" w:qFormat="1"/>' +
	'<w:lsdException w:name="Title" w:uiPriority="10" w:qFormat="1"/>' +
	'<w:lsdException w:name="toc 1" w:semiHidden="1" w:uiPriority="39" w:unhideWhenUsed="1"/></w:latentStyles>';

async function opened(styles: string, body = para('x')) {
	return loadDocx(await wordPackage({ styles, body }));
}

it('offers the latent styles Word lists, with the document latent priority and gallery flag', async () => {
	const { model } = await opened(LATENT + NORMAL);
	const choices = latentStyleChoices(model, model.latentStyles);
	const ids = choices.map((choice) => choice.id);
	expect(ids).toContain('Heading1');
	expect(ids).toContain('Strong');
	// Semi-hidden latent styles stay out until Heading 1 exists (then Heading 2 is offered).
	expect(ids).not.toContain('Heading2');
	expect(ids).not.toContain('TOC1');
	expect(choices.find((choice) => choice.id === 'Title')).toMatchObject({
		uiPriority: 10,
		quickFormat: true,
		kind: 'paragraph',
	});
	const withHeading1 = stylesForApply(model, model.latentStyles, 'Heading1')!;
	expect(latentStyleChoices(withHeading1, model.latentStyles).map((c) => c.id)).toContain(
		'Heading2',
	);
});

it('creates a built-in style on first apply with the XML Word 16 writes', async () => {
	const loaded = await opened(NORMAL);
	const catalogs = stylesForApply(loaded.model, undefined, 'Heading2')!;
	expect(catalogs.paragraphStyles!.styles.Heading2).toMatchObject({ name: 'heading 2' });
	expect(catalogs.characterStyles!.styles.Heading2Char).toMatchObject({ type: 'character' });
	Object.assign(loaded.model, catalogs);
	loaded.model.blocks = [{ type: 'paragraph', id: 'p', style: 'Heading2', runs: [{ text: 'x' }] }];
	const zip = await JSZip.loadAsync(await loaded.save());
	const xml = await zip.file('word/styles.xml')!.async('string');
	for (const style of BUILTIN_STYLE_DEFINITIONS['Heading 2']!.xml) expect(xml).toContain(style);
});

it('unhides a semi-hidden unhideWhenUsed style when it is applied, and saves that', async () => {
	const loaded = await opened(
		NORMAL +
			'<w:style w:type="paragraph" w:customStyle="1" w:styleId="Later"><w:name w:val="Later"/><w:semiHidden/><w:unhideWhenUsed/></w:style>',
	);
	const catalogs = stylesForApply(loaded.model, undefined, 'Later')!;
	expect(catalogs.paragraphStyles!.styles.Later!.semiHidden).toBeUndefined();
	expect(stylesForApply(loaded.model, undefined, 'Normal')).toBeUndefined();
	Object.assign(loaded.model, catalogs);
	const zip = await JSZip.loadAsync(await loaded.save());
	const xml = await zip.file('word/styles.xml')!.async('string');
	expect(xml).toMatch(/w:styleId="Later"><w:name w:val="Later"\/><w:unhideWhenUsed\/><\/w:style>/);
});

it("uses Word 16's latent settings for a document without a latentStyles table", async () => {
	const { model } = await opened(NORMAL);
	const ids = latentStyleChoices(model, undefined).map((choice) => choice.id);
	expect(ids).toEqual(expect.arrayContaining(['Heading1', 'Title', 'Strong', 'ListParagraph']));
	expect(ids).not.toContain('Heading2');
	expect(ids).not.toContain('TOC1');
	expect(ids).not.toContain('Caption');
});
