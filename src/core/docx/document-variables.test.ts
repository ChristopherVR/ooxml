import { expect, it } from 'vitest';
import { refreshComputedFields } from './computed-fields';
import { docVariableResult, readDocumentVariables } from './document-variables';
import { fieldNotice } from './field-notice';
import { loadDocx } from './parse';
import { code, complex, paragraph, template } from './mail-merge/test-fixture';
import type { Paragraph } from './model';
import { parseReadOnly, WORD_NS } from './xml';

const settings = (vars: string) =>
	`<w:settings xmlns:w="${WORD_NS}"><w:docVars>${vars}</w:docVars></w:settings>`;

it('reads the document variables of the settings part', () => {
	const root = parseReadOnly(
		settings(
			'<w:docVar w:name="Client" w:val="Acme Ltd"/><w:docVar w:name="Client" w:val="Second"/>' +
				'<w:docVar w:name="Empty" w:val=""/><w:docVar w:val="no name"/>',
		),
	).documentElement;
	expect(readDocumentVariables(root)).toEqual({ Client: 'Acme Ltd', Empty: '' });
	expect(
		readDocumentVariables(parseReadOnly(`<w:settings xmlns:w="${WORD_NS}"/>`).documentElement),
	).toBeUndefined();
});

it('shows a variable with the field formats, and keeps the result of an unknown one', () => {
	const variables = { Client: 'acme ltd' };
	expect(docVariableResult('DOCVARIABLE Client', variables)).toBe('acme ltd');
	expect(docVariableResult('DOCVARIABLE "client" \\* Upper', variables)).toBe('ACME LTD');
	expect(docVariableResult('DOCVARIABLE Missing', variables)).toBeUndefined();
	expect(docVariableResult('DOCVARIABLE', variables)).toBeUndefined();
	expect(docVariableResult('DOCVARIABLE Client', undefined)).toBeUndefined();
});

it('updates a DOCVARIABLE field from the loaded settings, saves it and drops it from the notice', async () => {
	const loaded = await template(paragraph(complex(code(' DOCVARIABLE Client '), 'old client')), {
		'word/settings.xml': settings('<w:docVar w:name="Client" w:val="Acme Ltd"/>'),
	});
	expect(loaded.model.documentVariables).toEqual({ Client: 'Acme Ltd' });
	const model = loaded.model;
	const refreshed = refreshComputedFields(model, { body: true });
	const text = (refreshed.blocks[0] as Paragraph).runs.map((run) => run.text).join('');
	expect(text).toBe('Acme Ltd');
	expect(fieldNotice([model.blocks])).toBeUndefined();
	const saved = await loadDocx(await loaded.save(refreshed));
	expect(saved.model.documentVariables).toEqual({ Client: 'Acme Ltd' });
	const savedText = (saved.model.blocks[0] as Paragraph).runs.map((run) => run.text).join('');
	expect(savedText).toBe('Acme Ltd');
});
