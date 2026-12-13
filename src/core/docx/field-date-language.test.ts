import { expect, it } from 'vitest';
import { computedFields } from './computed-fields';
import { docInfoFieldResult, docPropertyResult } from './doc-property-field';
import { mergeFields } from './mail-merge/index';
import { code, complex, paragraph, template } from './mail-merge/test-fixture';
import type { DocumentModel, Paragraph } from './model';

// The `\@` picture of a date field other than DATE and TIME names months and weekdays in the
// language of the run that shows the result, as DATE and TIME already do.

const properties = {
	core: { created: '2026-11-26T10:30:00Z', modified: '2026-11-26T10:30:00Z' },
	app: {},
	custom: [],
};

it('names months in the given language for document-information and DOCPROPERTY dates', () => {
	expect(docInfoFieldResult('CREATEDATE \\@ "d MMMM yyyy"', properties, 'fr-FR')).toBe(
		'26 novembre 2026',
	);
	expect(docPropertyResult('DOCPROPERTY CreateTime \\@ "dddd"', properties, 'de-DE')).toBe(
		'Donnerstag',
	);
	// Without a language the names stay English.
	expect(docInfoFieldResult('SAVEDATE \\@ "MMMM"', properties)).toBe('November');
});

it('reads the language from the run that shows the result', () => {
	const field = (instr: string, language?: string): Paragraph => ({
		type: 'paragraph',
		id: 'p1',
		runs: [
			{ text: '', fieldChar: 'begin', ...(language && { language }) },
			{ text: '', fieldCode: ` ${instr} ` },
			{ text: '', fieldChar: 'separate' },
			{ text: 'stale', ...(language && { language }) },
			{ text: '', fieldChar: 'end' },
		],
	});
	const model: DocumentModel = {
		blocks: [],
		page: {
			width: 816,
			height: 1056,
			marginTop: 96,
			marginRight: 96,
			marginBottom: 96,
			marginLeft: 96,
		},
		warnings: [],
		packageProperties: properties,
	};
	const fields = computedFields(model);
	const french = field('CREATEDATE \\@ "d MMMM yyyy"', 'fr-FR');
	expect(fields.result({ from: 0, instr: french.runs[1]!.fieldCode! }, french)?.text).toBe(
		'26 novembre 2026',
	);
	expect(fields.language({ from: 0 }, french)).toBe('fr-FR');
	const english = field('CREATEDATE \\@ "d MMMM yyyy"');
	expect(fields.result({ from: 0, instr: english.runs[1]!.fieldCode! }, english)?.text).toBe(
		'26 November 2026',
	);
});

it('names a merge field date in its run language unless the merge names a locale', async () => {
	const lang = '<w:rPr><w:lang w:val="fr-FR"/></w:rPr>';
	const loaded = await template(
		paragraph(complex(code(' MERGEFIELD When \\@ "d MMMM yyyy" '), '«When»')).replaceAll(
			'<w:r>',
			`<w:r>${lang}`,
		),
	);
	const values = { When: '2026-11-26' };
	const text = (model: DocumentModel) =>
		(model.blocks[0] as Paragraph).runs.map((run) => run.text).join('');
	expect(text((await mergeFields(loaded.model, { values })).model)).toBe('26 novembre 2026');
	expect(text((await mergeFields(loaded.model, { values }, { locale: 'en-GB' })).model)).toBe(
		'26 November 2026',
	);
});

it('inflects a Russian month after a day number, as DATE does', () => {
	expect(docInfoFieldResult('CREATEDATE \\@ "d MMMM yyyy"', properties, 'ru-RU')).toBe(
		'26 ноября 2026',
	);
	expect(docInfoFieldResult('CREATEDATE \\@ "MMMM yyyy"', properties, 'ru-RU')).toBe('ноябрь 2026');
});
