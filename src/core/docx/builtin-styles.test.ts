import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { BUILTIN_STYLE_DEFINITIONS } from './builtin-style-definitions.generated';
import { latentStyleChoices, stylesForApply } from './builtin-styles';
import { loadDocx } from './index';
import { computeListLabels, displayListLabel } from './numbering-format';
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

const ADDITIONAL_WORD_STYLES = [
	['Body Text', 'BodyText', 'paragraph'],
	['Body Text 2', 'BodyText2', 'paragraph'],
	['Body Text 3', 'BodyText3', 'paragraph'],
	['Body Text Indent', 'BodyTextIndent', 'paragraph'],
	['Body Text Indent 2', 'BodyTextIndent2', 'paragraph'],
	['Body Text Indent 3', 'BodyTextIndent3', 'paragraph'],
	['Body Text First Indent', 'BodyTextFirstIndent', 'paragraph'],
	['Body Text First Indent 2', 'BodyTextFirstIndent2', 'paragraph'],
	['Header', 'Header', 'paragraph'],
	['Footer', 'Footer', 'paragraph'],
	['Footnote Text', 'FootnoteText', 'paragraph'],
	['Footnote Reference', 'FootnoteReference', 'character'],
	['Endnote Text', 'EndnoteText', 'paragraph'],
	['Endnote Reference', 'EndnoteReference', 'character'],
	['Hyperlink', 'Hyperlink', 'character'],
	['FollowedHyperlink', 'FollowedHyperlink', 'character'],
	['Index 1', 'Index1', 'paragraph'],
	['Index 2', 'Index2', 'paragraph'],
	['Index 3', 'Index3', 'paragraph'],
	['Index 4', 'Index4', 'paragraph'],
	['Index 5', 'Index5', 'paragraph'],
	['Index 6', 'Index6', 'paragraph'],
	['Index 7', 'Index7', 'paragraph'],
	['Index 8', 'Index8', 'paragraph'],
	['Index 9', 'Index9', 'paragraph'],
	['Index Heading', 'IndexHeading', 'paragraph'],
	['Table of Authorities', 'TableofAuthorities', 'paragraph'],
	['TOA Heading', 'TOAHeading', 'paragraph'],
	['Table of Figures', 'TableofFigures', 'paragraph'],
	['Balloon Text', 'BalloonText', 'paragraph'],
	['Bibliography', 'Bibliography', 'paragraph'],
	['Block Text', 'BlockText', 'paragraph'],
	['Closing', 'Closing', 'paragraph'],
	['Comment Reference', 'CommentReference', 'character'],
	['Comment Text', 'CommentText', 'paragraph'],
	['Document Map', 'DocumentMap', 'paragraph'],
	['E-mail Signature', 'E-mailSignature', 'paragraph'],
	['Line Number', 'LineNumber', 'character'],
	['Page Number', 'PageNumber', 'character'],
	['Plain Text', 'PlainText', 'paragraph'],
	['Salutation', 'Salutation', 'paragraph'],
	['HTML Acronym', 'HTMLAcronym', 'character'],
	['HTML Address', 'HTMLAddress', 'paragraph'],
	['HTML Cite', 'HTMLCite', 'character'],
	['HTML Code', 'HTMLCode', 'character'],
	['HTML Definition', 'HTMLDefinition', 'character'],
	['HTML Keyboard', 'HTMLKeyboard', 'character'],
	['HTML Preformatted', 'HTMLPreformatted', 'paragraph'],
	['HTML Sample', 'HTMLSample', 'character'],
	['HTML Typewriter', 'HTMLTypewriter', 'character'],
	['HTML Variable', 'HTMLVariable', 'character'],
] as const;

it.each(ADDITIONAL_WORD_STYLES)(
	'exposes %s when latent settings allow it and saves its native definition',
	async (name, id, kind) => {
		const loaded = await opened(LATENT + NORMAL);
		const latent = loaded.model.latentStyles;
		expect(latentStyleChoices(loaded.model, latent)).toEqual(
			expect.arrayContaining([expect.objectContaining({ id, kind })]),
		);
		const catalogs = stylesForApply(loaded.model, latent, id)!;
		expect(catalogs.characterStyles?.styles[id]?.type).toBe(kind);
		Object.assign(loaded.model, catalogs);
		loaded.model.blocks = [
			{
				type: 'paragraph',
				id: 'p',
				...(kind === 'paragraph' && { style: id }),
				runs: [{ text: 'Sample', ...(kind === 'character' && { style: id }) }],
			},
		];
		const saved = await loaded.save();
		const zip = await JSZip.loadAsync(saved);
		const xml = await zip.file('word/styles.xml')!.async('string');
		const reference = BUILTIN_STYLE_DEFINITIONS[name]!;
		for (const definition of reference.xml) {
			const styleId = /w:styleId="([^"]+)"/.exec(definition)![1]!;
			expect(xml).toContain(`w:styleId="${styleId}"`);
		}
		const restored = await loadDocx(saved);
		const block = restored.model.blocks[0];
		expect(block?.type).toBe('paragraph');
		if (block?.type === 'paragraph') {
			expect(kind === 'paragraph' ? block.style : block.runs[0]?.style).toBe(id);
		}
		expect(restored.model.characterStyles?.styles[id]).toEqual(
			catalogs.characterStyles?.styles[id],
		);
		if (kind === 'paragraph')
			expect(restored.model.paragraphStyles?.styles[id]).toEqual(
				catalogs.paragraphStyles?.styles[id],
			);
	},
);

it('keeps a custom parent when the native style definition depends on it', async () => {
	const { model } = await opened(
		NORMAL +
			'<w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/><w:pPr><w:spacing w:after="300"/></w:pPr></w:style>',
	);
	const catalogs = stylesForApply(model, model.latentStyles, 'BodyTextFirstIndent')!;
	expect(catalogs.paragraphStyles?.styles.BodyText).toBe(model.paragraphStyles?.styles.BodyText);
	expect(catalogs.paragraphStyles?.styles.BodyTextFirstIndent?.basedOn).toBe('BodyText');
	expect(catalogs.characterStyles?.styles.BodyTextFirstIndentChar?.linkedStyle).toBe(
		'BodyTextFirstIndent',
	);
});

it('preserves Word’s hidden next style and its automatic redefine flag when applying Index Heading', async () => {
	const loaded = await opened(NORMAL);
	const catalogs = stylesForApply(loaded.model, undefined, 'IndexHeading')!;
	expect(catalogs.paragraphStyles?.styles.IndexHeading?.next).toBe('Index1');
	expect(catalogs.paragraphStyles?.styles.Index1?.semiHidden).toBe(true);
	Object.assign(loaded.model, catalogs);
	const zip = await JSZip.loadAsync(await loaded.save());
	const xml = await zip.file('word/styles.xml')!.async('string');
	const index = xml.match(/<w:style [^>]*w:styleId="Index1"[^>]*>[^]*?<\/w:style>/)?.[0];
	expect(index).toContain('<w:autoRedefine/>');
	expect(index).toMatch(/<w:semiHidden(?: w:val="1")?\/>/);
});

it('uses the serialized annotation names in Word latent settings', async () => {
	const { model } = await opened(NORMAL);
	const ids = latentStyleChoices(model, undefined).map((choice) => choice.id);
	expect(ids).not.toContain('CommentText');
	expect(ids).not.toContain('CommentReference');
	const installed = stylesForApply(model, undefined, 'CommentText');
	expect(installed?.paragraphStyles?.styles.CommentText).toMatchObject({
		name: 'annotation text',
		unhideWhenUsed: true,
	});
	expect(installed?.characterStyles?.styles.CommentTextChar?.linkedStyle).toBe('CommentText');
});

it.each([
	['ListContinue', 360],
	['ListContinue2', 720],
	['ListContinue3', 1080],
	['ListContinue4', 1440],
	['ListContinue5', 1800],
] as const)(
	'first-use %s keeps Word’s indentation without creating numbering',
	async (id, left) => {
		const loaded = await opened(NORMAL);
		const catalogs = stylesForApply(loaded.model, undefined, id);
		expect(catalogs?.paragraphStyles?.styles[id]).toMatchObject({ basedOn: 'Normal' });
		if (!catalogs) throw new Error('Expected native list continuation style');
		Object.assign(loaded.model, catalogs);
		loaded.model.blocks = [{ type: 'paragraph', id: 'p', style: id, runs: [{ text: 'x' }] }];
		const saved = await loaded.save();
		const zip = await JSZip.loadAsync(saved);
		const xml = await zip.file('word/styles.xml')!.async('string');
		const definition = /<w:style\b[^>]*>[^]*?<\/w:style>/g;
		const style = [...xml.matchAll(definition)].find(([entry]) =>
			entry.includes('w:styleId="' + id + '"'),
		)?.[0];
		expect(style).toContain('<w:ind w:left="' + left + '"/>');
		expect(style).toContain('<w:contextualSpacing/>');
		expect(style).not.toContain('<w:numPr');
		expect(zip.file('word/numbering.xml')).toBeNull();
		const reopened = await loadDocx(saved);
		expect(reopened.model.blocks[0]).toMatchObject({ type: 'paragraph', style: id });
		expect(reopened.model.paragraphStyles?.styles[id]).toEqual(
			catalogs.paragraphStyles?.styles[id],
		);
	},
);

it.each([
	['MacroText', 'macro', 'MacroTextChar'],
	['MessageHeader', 'Message Header', 'MessageHeaderChar'],
	['NoteHeading', 'Note Heading', 'NoteHeadingChar'],
	['NormalWeb', 'Normal (Web)', null],
] as const)(
	'first-use %s writes the native paragraph and linked styles',
	async (id, name, linked) => {
		const loaded = await opened(NORMAL);
		const catalogs = stylesForApply(loaded.model, undefined, id);
		expect(catalogs?.paragraphStyles?.styles[id]?.name).toBe(name);
		if (!catalogs) throw new Error('Expected native paragraph style');
		if (linked) expect(catalogs.characterStyles?.styles[linked]?.linkedStyle).toBe(id);
		Object.assign(loaded.model, catalogs);
		loaded.model.blocks = [{ type: 'paragraph', id: 'p', style: id, runs: [{ text: 'x' }] }];
		const reopened = await loadDocx(await loaded.save());
		expect(reopened.model.blocks[0]).toMatchObject({ type: 'paragraph', style: id });
		expect(reopened.model.paragraphStyles?.styles[id]).toEqual(
			catalogs.paragraphStyles?.styles[id],
		);
		if (linked) expect(reopened.model.characterStyles?.styles[linked]?.linkedStyle).toBe(id);
	},
);

it.each([
	['Date', 'Date', 'DateChar', undefined],
	['Signature', 'Signature', 'SignatureChar', '<w:ind w:left="4320"/>'],
	['EnvelopeAddress', 'envelope address', undefined, '<w:framePr '],
	['EnvelopeReturn', 'envelope return', undefined, '<w:sz w:val="20"/>'],
] as const)(
	'first-use %s survives saving with its native definition',
	async (id, name, linked, rawProperty) => {
		const loaded = await opened(NORMAL);
		const catalogs = stylesForApply(loaded.model, undefined, id);
		expect(catalogs?.paragraphStyles?.styles[id]).toMatchObject({ name, basedOn: 'Normal' });
		if (!catalogs) throw new Error('Expected a built-in style');
		if (linked) expect(catalogs.characterStyles?.styles[linked]?.linkedStyle).toBe(id);
		Object.assign(loaded.model, catalogs);
		loaded.model.blocks = [{ type: 'paragraph', id: 'p', style: id, runs: [{ text: 'Sample' }] }];
		const saved = await loaded.save();
		if (rawProperty) {
			const zip = await JSZip.loadAsync(saved);
			const xml = await zip.file('word/styles.xml')!.async('string');
			const own = [...xml.matchAll(/<w:style\b[^>]*>[^]*?<\/w:style>/g)].find(([entry]) =>
				entry.includes('w:styleId="' + id + '"'),
			)?.[0];
			expect(own).toContain(rawProperty);
		}
		const reopened = await loadDocx(saved);
		expect(reopened.model.blocks[0]).toMatchObject({ type: 'paragraph', style: id });
		expect(reopened.model.paragraphStyles?.styles[id]).toEqual(
			catalogs.paragraphStyles?.styles[id],
		);
	},
);

it('materializes Normal Indent with the native half-inch left indent', async () => {
	const loaded = await opened(NORMAL);
	const catalogs = stylesForApply(loaded.model, undefined, 'NormalIndent');
	expect(catalogs?.paragraphStyles?.styles.NormalIndent).toMatchObject({ basedOn: 'Normal' });
	if (!catalogs) throw new Error('Expected Normal Indent');
	Object.assign(loaded.model, catalogs);
	loaded.model.blocks = [
		{ type: 'paragraph', id: 'p', style: 'NormalIndent', runs: [{ text: 'Sample' }] },
	];
	const saved = await loaded.save();
	const zip = await JSZip.loadAsync(saved);
	const xml = await zip.file('word/styles.xml')!.async('string');
	expect(xml).toContain(BUILTIN_STYLE_DEFINITIONS['Normal Indent']!.xml[0]);
	expect((await loadDocx(saved)).model.blocks[0]).toMatchObject({
		type: 'paragraph',
		style: 'NormalIndent',
	});
});

it('materializes Comment Subject with its native linked and next styles', async () => {
	const loaded = await opened(NORMAL);
	const catalogs = stylesForApply(loaded.model, undefined, 'CommentSubject');
	expect(catalogs?.paragraphStyles?.styles.CommentSubject).toMatchObject({
		name: 'annotation subject',
		basedOn: 'CommentText',
		next: 'CommentText',
	});
	expect(catalogs?.paragraphStyles?.styles.CommentText?.semiHidden).toBe(true);
	expect(catalogs?.characterStyles?.styles.CommentSubjectChar).toMatchObject({
		basedOn: 'CommentTextChar',
		linkedStyle: 'CommentSubject',
	});
	if (!catalogs) throw new Error('Expected Comment Subject');
	Object.assign(loaded.model, catalogs);
	loaded.model.blocks = [
		{ type: 'paragraph', id: 'p', style: 'CommentSubject', runs: [{ text: 'Sample' }] },
	];
	const saved = await loaded.save();
	const zip = await JSZip.loadAsync(saved);
	const xml = await zip.file('word/styles.xml')!.async('string');
	for (const style of BUILTIN_STYLE_DEFINITIONS['Comment Subject']!.xml)
		expect(xml).toContain(style);
	const reopened = await loadDocx(saved);
	expect(reopened.model.blocks[0]).toMatchObject({ style: 'CommentSubject' });
	expect(reopened.model.paragraphStyles?.styles.CommentSubject?.next).toBe('CommentText');
});

it('keeps native Placeholder Text semi-hidden on application, save and reopen', async () => {
	const loaded = await opened(NORMAL);
	const priorIds = latentStyleChoices(loaded.model, undefined).map(({ id }) => id);
	for (const id of ['NormalIndent', 'CommentSubject', 'PlaceholderText']) {
		expect(priorIds).not.toContain(id);
	}
	const catalogs = stylesForApply(loaded.model, undefined, 'PlaceholderText');
	expect(catalogs?.characterStyles?.styles.PlaceholderText).toMatchObject({
		type: 'character',
		basedOn: 'DefaultParagraphFont',
		semiHidden: true,
	});
	if (!catalogs) throw new Error('Expected Placeholder Text');
	Object.assign(loaded.model, catalogs);
	loaded.model.blocks = [
		{ type: 'paragraph', id: 'p', runs: [{ text: 'Sample', style: 'PlaceholderText' }] },
	];
	const saved = await loaded.save();
	const zip = await JSZip.loadAsync(saved);
	const xml = await zip.file('word/styles.xml')!.async('string');
	expect(xml).toContain(BUILTIN_STYLE_DEFINITIONS['Placeholder Text']!.xml[0]);
	const reopened = await loadDocx(saved);
	expect(reopened.model.blocks[0]).toMatchObject({ runs: [{ style: 'PlaceholderText' }] });
	expect(reopened.model.characterStyles?.styles.PlaceholderText?.semiHidden).toBe(true);
});

it.each([
	['z-TopofForm', 'HTML Top of Form', 'bottom'],
	['z-BottomofForm', 'HTML Bottom of Form', 'top'],
] as const)(
	'preserves Word’s legacy form style %s without listing it',
	async (id, name, border) => {
		const loaded = await opened(LATENT + NORMAL);
		expect(
			latentStyleChoices(loaded.model, loaded.model.latentStyles).map((s) => s.id),
		).not.toContain(id);
		const catalogs = stylesForApply(loaded.model, loaded.model.latentStyles, id);
		expect(catalogs?.paragraphStyles?.styles[id]).toMatchObject({
			name,
			hidden: true,
			next: 'Normal',
			linkedStyle: id + 'Char',
		});
		expect(catalogs?.characterStyles?.styles[id + 'Char']).toMatchObject({
			type: 'character',
			linkedStyle: id,
			formatting: { vanish: true },
		});
		Object.assign(loaded.model, catalogs);
		loaded.model.blocks = [{ type: 'paragraph', id: 'p', style: id, runs: [{ text: 'Sample' }] }];
		const saved = await loaded.save();
		const reopened = await loadDocx(saved);
		expect(reopened.model.blocks[0]).toMatchObject({ type: 'paragraph', style: id });
		const xml = await (await JSZip.loadAsync(saved)).file('word/styles.xml')!.async('string');
		const own = [...xml.matchAll(/<w:style\b[^>]*>[^]*?<\/w:style>/g)].find(([entry]) =>
			entry.includes('w:styleId="' + id + '"'),
		)?.[0];
		expect(own).toMatch(new RegExp('<w:' + border + '\\b[^>]*w:sz="6"'));
		expect(own).toMatch(/<w:vanish(?: w:val="1")?\/>/);
	},
);

it.each([1, 2, 3, 4, 5])('creates the native package for List Number level %i', async (level) => {
	const id = level === 1 ? 'ListNumber' : `ListNumber${level}`;
	const loaded = await opened(NORMAL, para('First') + para('Second'));
	expect(latentStyleChoices(loaded.model, undefined).some((style) => style.id === id)).toBe(false);
	const installed = stylesForApply(loaded.model, undefined, id);
	expect(installed?.numberingToInstall?.nums['1']).toEqual({ id: '1', abstractNumId: '0' });
	if (!installed?.numberingToInstall) throw new Error('List Number definition missing.');
	const model = {
		...loaded.model,
		paragraphStyles: installed.paragraphStyles!,
		characterStyles: installed.characterStyles!,
		numberingCatalog: installed.numberingToInstall,
		blocks: loaded.model.blocks.map((block) =>
			block.type === 'paragraph' ? { ...block, style: id } : block,
		),
	};
	expect(stylesForApply(model, undefined, id)).toBeUndefined();
	const saved = await loadDocx(await loaded.save(model));
	expect(saved.model.numberingCatalog?.abstractNums['0']).toMatchObject({
		singleLevel: true,
		levels: {
			0: {
				paragraphStyleId: id,
				tabStopTwips: level * 360,
				indentLeftTwips: level * 360,
				hangingTwips: 360,
			},
		},
	});
	expect([...computeListLabels(saved.model).values()].map((label) => label.text)).toEqual([
		'1.',
		'2.',
	]);
});

it.each([1, 2, 3, 4, 5])(
	'creates Word List Bullet %i and keeps its Symbol marker after saving',
	async (level) => {
		const id = level === 1 ? 'ListBullet' : `ListBullet${level}`;
		const loaded = await opened(NORMAL, para('First') + para('Second'));
		expect(latentStyleChoices(loaded.model, undefined).some((style) => style.id === id)).toBe(
			false,
		);
		const installed = stylesForApply(loaded.model, undefined, id);
		if (!installed?.numberingToInstall) throw new Error('List Bullet definition missing.');
		const model = {
			...loaded.model,
			paragraphStyles: installed.paragraphStyles!,
			characterStyles: installed.characterStyles!,
			numberingCatalog: installed.numberingToInstall,
			blocks: loaded.model.blocks.map((block) =>
				block.type === 'paragraph' ? { ...block, style: id } : block,
			),
		};
		expect(stylesForApply(model, undefined, id)).toBeUndefined();
		const saved = await loadDocx(await loaded.save(model));
		expect(saved.model.numberingCatalog?.abstractNums['0']).toMatchObject({
			singleLevel: true,
			levels: {
				0: {
					paragraphStyleId: id,
					tabStopTwips: level * 360,
					indentLeftTwips: level * 360,
					hangingTwips: 360,
				},
			},
		});
		for (const label of computeListLabels(saved.model).values()) {
			expect(label.text).toBe('\uf0b7');
			expect(label.markerFormat?.fontFamily).toBe('Symbol');
			expect(displayListLabel(label.text, label.markerFormat?.fontFamily)).toBe('•');
		}
		expect(computeListLabels(saved.model).size).toBe(2);
	},
);

it.each([1, 2, 3, 4, 5])('applies plain Word List style %i without numbering', async (level) => {
	const suffix = level === 1 ? '' : String(level);
	const id = 'List' + suffix;
	const name = suffix ? 'List ' + suffix : 'List';
	const hidden = await opened(NORMAL);
	expect(latentStyleChoices(hidden.model, undefined).map((style) => style.id)).not.toContain(id);
	const latent = `<w:latentStyles w:defSemiHidden="1"><w:lsdException w:name="${name}" w:semiHidden="0" w:unhideWhenUsed="1"/></w:latentStyles>`;
	const loaded = await opened(latent + NORMAL);
	expect(
		latentStyleChoices(loaded.model, loaded.model.latentStyles).map((style) => style.id),
	).toContain(id);
	const applied = stylesForApply(loaded.model, loaded.model.latentStyles, id);
	if (!applied) throw new Error('Expected native unmarked List style');
	expect(applied.numberingToInstall).toBeUndefined();
	Object.assign(loaded.model, applied);
	loaded.model.blocks = [{ type: 'paragraph', id: 'p', style: id, runs: [{ text: 'x' }] }];
	const saved = await loaded.save();
	const zip = await JSZip.loadAsync(saved);
	const rawStyles = await zip.file('word/styles.xml')!.async('string');
	const style = [...rawStyles.matchAll(/<w:style\b[^>]*>[^]*?<\/w:style>/g)].find(([entry]) =>
		entry.includes(`w:styleId="${id}"`),
	)?.[0];
	expect(style).toContain(`<w:ind w:left="${level * 360}" w:hanging="360"/>`);
	expect(style).toContain('<w:contextualSpacing/>');
	expect(style).not.toContain('<w:numPr');
	expect(zip.file('word/numbering.xml')).toBeNull();
	const reopened = await loadDocx(saved);
	expect(reopened.model.blocks[0]).toMatchObject({ type: 'paragraph', style: id });
	expect(computeListLabels(reopened.model).size).toBe(0);
});

it.each([
	['Hashtag', 'Hashtag', '#2B579A'],
	['Mention', 'Mention', '#2B579A'],
	['UnresolvedMention', 'Unresolved Mention', '#605E5C'],
] as const)('materializes native inline color and shading for %s', async (id, name, color) => {
	const latent = `<w:latentStyles w:defSemiHidden="1"><w:lsdException w:name="${name}" w:semiHidden="0" w:unhideWhenUsed="1"/></w:latentStyles>`;
	const loaded = await opened(latent + NORMAL);
	expect(latentStyleChoices(loaded.model, undefined).map((style) => style.id)).not.toContain(id);
	expect(latentStyleChoices(loaded.model, loaded.model.latentStyles)).toContainEqual(
		expect.objectContaining({ id, name, kind: 'character' }),
	);
	const installed = stylesForApply(loaded.model, loaded.model.latentStyles, id);
	expect(installed?.characterStyles?.styles[id]).toMatchObject({
		name,
		type: 'character',
		basedOn: 'DefaultParagraphFont',
		formatting: { color, shadingFill: '#E1DFDD' },
	});
	Object.assign(loaded.model, installed);
	loaded.model.blocks = [{ type: 'paragraph', id: 'p', runs: [{ text: 'Sample', style: id }] }];
	const docx = await loaded.save();
	const reopened = await loadDocx(docx);
	expect(reopened.model.blocks[0]).toMatchObject({
		type: 'paragraph',
		runs: [{ text: 'Sample', style: id }],
	});
	expect(reopened.model.characterStyles?.styles[id]?.formatting).toMatchObject({
		color,
		shadingFill: '#E1DFDD',
	});
});

it('materializes and reopens desktop Word Smart Link character formatting', async () => {
	const id = 'SmartLink';
	const name = 'Smart Link';
	const latent =
		'<w:latentStyles w:defSemiHidden="1"><w:lsdException w:name="Smart Link" w:semiHidden="0" w:unhideWhenUsed="1"/></w:latentStyles>';
	const loaded = await opened(latent + NORMAL);
	expect(latentStyleChoices(loaded.model, undefined).map((style) => style.id)).not.toContain(id);
	expect(latentStyleChoices(loaded.model, loaded.model.latentStyles)).toContainEqual(
		expect.objectContaining({ id, name, kind: 'character' }),
	);
	const native = { color: '#0000FF', underline: true, shadingFill: '#F3F2F1' };
	const installed = stylesForApply(loaded.model, loaded.model.latentStyles, id);
	expect(installed?.characterStyles?.styles[id]).toMatchObject({
		name,
		type: 'character',
		basedOn: 'DefaultParagraphFont',
		formatting: native,
	});
	Object.assign(loaded.model, installed);
	loaded.model.blocks = [{ type: 'paragraph', id: 'p', runs: [{ text: 'Sample', style: id }] }];
	const reopened = await loadDocx(await loaded.save());
	expect(reopened.model.blocks[0]).toMatchObject({
		type: 'paragraph',
		runs: [{ text: 'Sample', style: id }],
	});
	expect(reopened.model.characterStyles?.styles[id]?.formatting).toMatchObject(native);
});

it('materializes Smart Hyperlink with inherited color and dotted underline, separate from Smart Link', async () => {
	const id = 'SmartHyperlink';
	const name = 'Smart Hyperlink';
	const latent =
		'<w:latentStyles w:defSemiHidden="1"><w:lsdException w:name="Smart Hyperlink" w:semiHidden="0" w:unhideWhenUsed="1"/></w:latentStyles>';
	const loaded = await opened(latent + NORMAL);
	expect(latentStyleChoices(loaded.model, undefined).map((style) => style.id)).not.toContain(id);
	expect(latentStyleChoices(loaded.model, loaded.model.latentStyles)).toContainEqual(
		expect.objectContaining({ id, name, kind: 'character' }),
	);
	const installed = stylesForApply(loaded.model, loaded.model.latentStyles, id);
	Object.assign(loaded.model, installed);
	loaded.model.blocks = [{ type: 'paragraph', id: 'p', runs: [{ text: 'Sample', style: id }] }];
	const reopened = await loadDocx(await loaded.save());
	const style = reopened.model.characterStyles?.styles[id];
	expect(style).toMatchObject({
		name,
		type: 'character',
		basedOn: 'DefaultParagraphFont',
		formatting: { underline: true, underlineStyle: 'dotted' },
	});
	expect(style?.formatting.color).toBeUndefined();
	expect(style?.formatting.shadingFill).toBeUndefined();
	expect(reopened.model.blocks[0]).toMatchObject({
		type: 'paragraph',
		runs: [{ text: 'Sample', style: id }],
	});
});
