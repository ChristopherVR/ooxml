import { describe, expect, it } from 'vitest';
import { listFormFields } from './form-fill-fields';
import { fillFormFields } from './form-fill-write';
import { loadDocx } from './index';
import type { DocumentModel } from './model';
import { formTemplateFixture, paragraph, textRun } from './test-support/form-template-fixture';

const char = (type: string, data = '') =>
	`<w:r><w:fldChar w:fldCharType="${type}">${data}</w:fldChar></w:r>`;
let bookmark = 100;
const bookmarked = (name: string, content: string) => {
	const id = ++bookmark;
	return `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${content}<w:bookmarkEnd w:id="${id}"/>`;
};
/** A legacy text field, bookmarked as Word does it, that calculates on exit. */
const field = (name: string, input: string, ...result: string[]) =>
	bookmarked(
		name,
		char(
			'begin',
			`<w:ffData><w:name w:val="${name}"/><w:enabled/><w:calcOnExit/><w:textInput>${input}</w:textInput></w:ffData>`,
		) +
			'<w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r>' +
			char('separate') +
			result.join('') +
			char('end'),
	);
const number = (name: string, ...result: string[]) =>
	field(name, '<w:type w:val="number"/>', ...result);
const total = (formula: string) =>
	paragraph(
		field(
			'Total',
			`<w:type w:val="calculated"/><w:default w:val="${formula}"/><w:format w:val="0.00"/>`,
			textRun('0'),
		),
	);

const load = async (body: string, header?: string) =>
	loadDocx(await formTemplateFixture({ body, ...(header && { header }) }));
const totalOf = (model: DocumentModel) =>
	listFormFields(model).find(({ id }) => id === 'field:Total')?.value;

describe('calculations of a form filled without the editor', () => {
	it('read a bookmark inside one paragraph, and are saved', async () => {
		const loaded = await load(
			paragraph(
				textRun('Item 7 costs ') + bookmarked('Price', textRun('1,250.50')) + textRun(' net'),
			) +
				paragraph(number('Qty', textRun('1'))) +
				total('=PRICE*Qty'),
		);
		const { model } = fillFormFields(loaded.model, { 'field:Qty': 3 });
		expect(totalOf(model)).toBe('3751.50');
		expect(totalOf((await loadDocx(await loaded.save(model))).model)).toBe('3751.50');
	});

	it('read a bookmark after text that the same call filled in, and one in a header', async () => {
		const loaded = await load(
			paragraph(
				number('Qty', textRun('1')) + textRun(' at 9 or ') + bookmarked('Price', textRun('12')),
			) + total('=Price*Qty+Fee'),
			paragraph(textRun('Fee: ') + bookmarked('Fee', textRun('5'))),
		);
		expect(totalOf(fillFormFields(loaded.model, { 'field:Qty': 1000 }).model)).toBe('12005.00');
	});

	it('read a bookmark in a cell of a nested table', async () => {
		const cell = (content: string) => `<w:tc><w:tcPr/>${content}</w:tc>`;
		const table = (content: string) =>
			`<w:tbl><w:tblPr/><w:tblGrid/><w:tr>${cell(content)}</w:tr></w:tbl>`;
		const loaded = await load(
			table(table(paragraph(bookmarked('Price', textRun('4')))) + paragraph('')) +
				paragraph(number('Qty', textRun('1'))) +
				total('=Price*Qty'),
		);
		expect(totalOf(fillFormFields(loaded.model, { 'field:Qty': 2 }).model)).toBe('8.00');
	});

	it('read a value in several formats', async () => {
		const loaded = await load(
			paragraph(number('Rate', textRun('1'), textRun('2', '<w:b/>'))) +
				paragraph(number('Qty', textRun('1'))) +
				total('=Rate*Qty'),
		);
		expect(totalOf(fillFormFields(loaded.model, { 'field:Qty': 2 }).model)).toBe('24.00');
	});

	it('keep their result for a bookmark that is missing, repeated or not only text', async () => {
		const qty = paragraph(number('Qty', textRun('1')));
		for (const [body, formula] of [
			['', '=Qty+Missing'],
			[paragraph(bookmarked('A', textRun('5'))).repeat(2), '=Qty+A'],
			[paragraph(bookmarked('A', textRun('5') + number('B', textRun('6')))), '=Qty+A'],
			[
				paragraph('<w:bookmarkStart w:id="90" w:name="A"/>' + textRun('5')) +
					paragraph(textRun('6') + '<w:bookmarkEnd w:id="90"/>'),
				'=Qty+A',
			],
		] as const) {
			const loaded = await load(body + qty + total(formula));
			expect(totalOf(fillFormFields(loaded.model, { 'field:Qty': 2 }).model), body).toBe('0');
		}
	});
});
