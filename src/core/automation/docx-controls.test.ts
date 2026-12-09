import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { createDocument, type Paragraph, type TextRun } from '../docx/model';
import { loadDocx } from '../docx/parse';
import { saveDocx } from '../docx/save';
import { WORD_NS } from '../docx/xml';
import {
	setDocxContentControlProperties,
	unwrapDocxContentControl,
	wrapDocxContentControl,
} from './docx-controls';
import { fillDocxFormFields, listDocxFormFields } from './docx-forms';
import { findAutomationTool } from './tools/index';

const documentXml = async (bytes: Uint8Array) =>
	(await (await JSZip.loadAsync(bytes)).file('word/document.xml')?.async('string')) ?? '';

/** A document of one paragraph per run list, with the ids the parser gives them. */
async function docx(...paragraphs: TextRun[][]) {
	const model = createDocument();
	model.blocks = paragraphs.map((runs, i) => ({ type: 'paragraph', id: `p${i}`, runs }));
	const bytes = await saveDocx(model);
	const ids = (await loadDocx(bytes)).model.blocks.map((block) => block.id);
	return { bytes, ids };
}

const paragraphs = async (bytes: Uint8Array) =>
	(await loadDocx(bytes)).model.blocks.filter((b): b is Paragraph => b.type === 'paragraph');
describe('wrapping a passage in a content control', () => {
	it('wraps runs inline with a tag and title, keeping the text around it', async () => {
		const { bytes, ids } = await docx([
			{ text: 'Ship to ' },
			{ text: 'Main', bold: true },
			{ text: ' Street' },
			{ text: ' today.', italic: true },
		]);
		const { bytes: out, id } = await wrapDocxContentControl(bytes, {
			level: 'inline',
			paragraphId: ids[0]!,
			firstRunIndex: 1,
			lastRunIndex: 2,
			tag: 'City',
			alias: 'City',
			lock: 'sdtLocked',
		});
		expect(id).toMatch(/^\d+$/u);
		const xml = await documentXml(out);
		expect(xml).toMatch(
			new RegExp(
				`<w:r><w:t xml:space="preserve">Ship to </w:t></w:r><w:sdt><w:sdtPr><w:alias w:val="City"/><w:tag w:val="City"/><w:id w:val="${id}"/><w:lock w:val="sdtLocked"/>(<w:richText/>)?</w:sdtPr><w:sdtContent><w:r><w:rPr><w:b/>`,
				'u',
			),
		);
		const [paragraph] = await paragraphs(out);
		expect(paragraph!.runs.map((run) => [run.text, run.contentControl?.id])).toEqual([
			['Ship to ', undefined],
			['Main', id],
			[' Street', id],
			[' today.', undefined],
		]);
		expect(paragraph!.runs[3]!.italic).toBe(true);
		expect((await listDocxFormFields(out)).fields).toMatchObject([
			{ id: `control:${id}`, type: 'text', value: 'Main Street' },
		]);
	});

	it('makes lists, dates and checkboxes that the form tools then fill', async () => {
		const { bytes, ids } = await docx([{ text: 'New' }], [{ text: '2026-12-09' }], [{ text: '☐' }]);
		const status = await wrapDocxContentControl(bytes, {
			level: 'inline',
			paragraphId: ids[0]!,
			firstRunIndex: 0,
			kind: 'dropDownList',
			tag: 'Status',
			items: [{ display: 'New' }, { display: 'Closed', value: 'closed' }],
		});
		const date = await wrapDocxContentControl(status.bytes, {
			level: 'inline',
			paragraphId: ids[1]!,
			firstRunIndex: 0,
			kind: 'date',
			tag: 'OrderDate',
			dateFormat: 'yyyy-MM-dd',
		});
		const box = await wrapDocxContentControl(date.bytes, {
			level: 'inline',
			paragraphId: ids[2]!,
			firstRunIndex: 0,
			kind: 'checkbox',
			tag: 'Shipped',
		});
		const xml = await documentXml(box.bytes);
		expect(xml).toContain(
			'<w:dropDownList><w:listItem w:displayText="New" w:value="New"/><w:listItem w:displayText="Closed" w:value="closed"/></w:dropDownList>',
		);
		expect(xml).toContain('<w:dateFormat w:val="yyyy-MM-dd"/>');
		expect(xml).toMatch(/<w14:checkbox><w14:checked w14:val="0"\/>/u);
		const { fields } = await listDocxFormFields(box.bytes);
		expect(fields.map((field) => [field.id, field.type, field.value])).toEqual([
			[`control:${status.id}`, 'dropdown', 'New'],
			[`control:${date.id}`, 'date', '2026-12-09'],
			[`control:${box.id}`, 'checkbox', false],
		]);
		const filled = await fillDocxFormFields(box.bytes, {
			[`control:${status.id}`]: 'Closed',
			[`control:${box.id}`]: true,
		});
		expect(filled.results.every((result) => result.ok)).toBe(true);
	});

	it('wraps consecutive body paragraphs in one block control', async () => {
		const { bytes, ids } = await docx([{ text: 'Before' }], [{ text: 'One' }], [{ text: 'Two' }]);
		const { bytes: out, id } = await wrapDocxContentControl(bytes, {
			level: 'block',
			paragraphId: ids[1]!,
			lastParagraphId: ids[2]!,
			tag: 'Terms',
			alias: 'Terms',
		});
		const xml = await documentXml(out);
		expect(xml.match(/<w:sdt>/gu)).toHaveLength(1);
		expect(xml).toMatch(
			/<w:sdtContent><w:p\b.*?<w:t>One<\/w:t>.*?<\/w:p><w:p\b.*?<w:t>Two<\/w:t>.*?<\/w:p><\/w:sdtContent><\/w:sdt>/u,
		);
		const reloaded = await paragraphs(out);
		expect(
			reloaded.map((p) => [p.runs[0]?.text, p.contentControl?.id, p.contentControl?.tag]),
		).toEqual([
			['Before', undefined, undefined],
			['One', id, 'Terms'],
			['Two', id, 'Terms'],
		]);
		expect(reloaded[1]!.contentControl).toMatchObject({ level: 'block', alias: 'Terms' });
	});

	it('refuses nesting, fields and kinds that do not fit the passage', async () => {
		const { bytes, ids } = await docx(
			[{ text: 'a' }, { text: 'b', field: { instr: 'PAGE', simple: true } }, { text: 'c' }],
			[{ text: 'd' }],
		);
		const inline = (extra: object) =>
			wrapDocxContentControl(bytes, { level: 'inline', paragraphId: ids[0]!, ...extra });
		await expect(inline({ firstRunIndex: 0, lastRunIndex: 1, kind: 'text' })).rejects.toThrow(
			'field',
		);
		await expect(inline({ firstRunIndex: 2, lastRunIndex: 1 })).rejects.toThrow('do not exist');
		await expect(inline({ firstRunIndex: 0, kind: 'checkbox' })).rejects.toThrow('checkbox');
		await expect(inline({ firstRunIndex: 0, kind: 'comboBox' })).rejects.toThrow('needs items');
		await expect(inline({ firstRunIndex: 0, items: [{ display: 'x' }] })).rejects.toThrow(
			'needs items',
		);
		const once = await inline({ firstRunIndex: 0 });
		await expect(
			wrapDocxContentControl(once.bytes, {
				level: 'inline',
				paragraphId: ids[0]!,
				firstRunIndex: 0,
			}),
		).rejects.toThrow('already in a content control');
		const block = (bytesIn: Uint8Array, extra: object) =>
			wrapDocxContentControl(bytesIn, { level: 'block', paragraphId: ids[1]!, ...extra });
		await expect(block(bytes, { kind: 'date' })).rejects.toThrow('rich text');
		await expect(block(bytes, { lastParagraphId: ids[0]! })).rejects.toThrow('at or after');
		const wrapped = await block(bytes, {});
		await expect(block(wrapped.bytes, {})).rejects.toThrow('already in a block content control');
	});

	it('wraps a whole simple or complex field, not part of one', async () => {
		const r = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
		const char = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
		const code = (instr: string) =>
			`<w:r><w:instrText xml:space="preserve">${instr}</w:instrText></w:r>`;
		const complex = (instr: string, result: string) =>
			char('begin') + code(instr) + char('separate') + r(result) + char('end');
		const simple = (instr: string, ...results: string[]) =>
			`<w:fldSimple w:instr="${instr}">${results.map(r).join('')}</w:fldSimple>`;
		const zip = await JSZip.loadAsync(await saveDocx(createDocument()));
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${WORD_NS}"><w:body>` +
				`<w:p>${r('Total ')}${simple(' MERGEFIELD Total ', '«Total»')}${r(', page ')}${complex(' PAGE ', '1')}${r('.')}</w:p>` +
				`<w:p>${simple(' = 2 + 2 ', '0', '0')}</w:p>` +
				`<w:p>${char('begin')}${code(' IF ')}${complex(' = 3 ', '3')}${code(' = 3 "yes" "no" ')}${char('separate')}${r('yes')}${char('end')}</w:p>` +
				'<w:sectPr/></w:body></w:document>',
		);
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		const ids = (await paragraphs(bytes)).map((paragraph) => paragraph.id);
		const inline = (paragraph: number, first: number, last = first, extra: object = {}) =>
			wrapDocxContentControl(bytes, {
				level: 'inline',
				paragraphId: ids[paragraph]!,
				firstRunIndex: first,
				lastRunIndex: last,
				...extra,
			});
		const [simpleField, complexField] = [await inline(0, 1), await inline(0, 3, 7)];
		const fields = (xml: string) =>
			xml.match(/<w:sdtContent>.*?<\/w:sdtContent>/gu)?.map((content) =>
				content
					.replace(/<w:fldSimple w:instr="([^"]*)">/gu, '{S$1:')
					.replace(/<w:fldChar w:fldCharType="(\w+)"\/>/gu, '{$1}')
					.replace(/<w:instrText[^>]*>([^<]*)<\/w:instrText>/gu, '$1')
					.replace(/<w:t[^>]*>([^<]*)<\/w:t>/gu, '$1')
					.replace(/<\/w:fldSimple>/gu, '}')
					.replace(/<[^>]+>/gu, ''),
			);
		expect(fields(await documentXml(simpleField.bytes))).toEqual(['{S MERGEFIELD Total :«Total»}']);
		expect(fields(await documentXml(complexField.bytes))).toEqual([
			'{begin} PAGE {separate}1{end}',
		]);
		const [reread] = await paragraphs(complexField.bytes);
		expect(reread!.runs.map((run) => run.contentControl?.id)).toEqual([
			undefined,
			undefined,
			undefined,
			...Array(5).fill(complexField.id),
			undefined,
		]);
		for (const [paragraph, first, last] of [
			[0, 3, 5],
			[0, 6, 6],
			[0, 7, 8],
			[1, 0, 0],
			[2, 2, 6],
		] as const)
			await expect(inline(paragraph, first, last)).rejects.toThrow('whole fields only');
		await expect(inline(0, 1, 1, { kind: 'text' })).rejects.toThrow('rich text');
		await expect(inline(2, 0, 10)).resolves.toMatchObject({ id: expect.any(String) });
	});

	it('runs through the shared tool definitions', async () => {
		const tool = findAutomationTool('docx_wrap_content_control');
		if (tool?.kind !== 'edit') throw new Error('docx_wrap_content_control is not an edit tool');
		const { bytes, ids } = await docx([{ text: 'Seattle' }]);
		const result = (await tool.run(bytes, {
			level: 'inline',
			paragraphId: ids[0],
			firstRunIndex: 0,
			tag: 'City',
			placeholder: true,
		})) as { bytes: Uint8Array; id: string };
		expect(await documentXml(result.bytes)).toContain('<w:showingPlcHdr/>');
		await expect(
			tool.run(bytes, { level: 'inline', paragraphId: ids[0], kind: 'x' }),
		).rejects.toThrow('Invalid docx_wrap_content_control parameters');
	});
});

describe('unwrapping a content control and changing its properties', () => {
	async function wrapped() {
		const { bytes, ids } = await docx(
			[{ text: 'Ship to ' }, { text: 'Seattle', bold: true }, { text: '.' }],
			[{ text: 'One' }],
			[{ text: 'Two' }],
		);
		const city = await wrapDocxContentControl(bytes, {
			level: 'inline',
			paragraphId: ids[0]!,
			firstRunIndex: 1,
			tag: 'City',
		});
		const block = await wrapDocxContentControl(city.bytes, {
			level: 'block',
			paragraphId: ids[1]!,
			lastParagraphId: ids[2]!,
			tag: 'Terms',
		});
		return { bytes: block.bytes, city: city.id, block: block.id };
	}

	it('unwraps inline and block controls and keeps their content and formatting', async () => {
		const { bytes, city, block } = await wrapped();
		const inline = await unwrapDocxContentControl(bytes, `control:${city}`);
		const xml = await documentXml(inline.bytes);
		expect(xml.match(/<w:sdt>/gu)).toHaveLength(1);
		const [first] = await paragraphs(inline.bytes);
		expect(first!.runs.map((run) => [run.text, run.bold ?? false, run.contentControl])).toEqual([
			['Ship to ', false, undefined],
			['Seattle', true, undefined],
			['.', false, undefined],
		]);
		const both = await unwrapDocxContentControl(inline.bytes, block);
		expect(await documentXml(both.bytes)).not.toContain('<w:sdt>');
		expect((await paragraphs(both.bytes)).map((p) => [p.runs[0]?.text, p.contentControl])).toEqual([
			['Ship to ', undefined],
			['One', undefined],
			['Two', undefined],
		]);
		await expect(unwrapDocxContentControl(both.bytes, block)).rejects.toThrow('No content control');
	});

	it('changes or clears the tag, title, lock, items and date format', async () => {
		const { bytes, city } = await wrapped();
		const renamed = await setDocxContentControlProperties(bytes, 'tag:City', {
			tag: 'Town',
			alias: 'Town',
			lock: 'contentLocked',
		});
		expect(renamed.id).toBe(city);
		const xml = await documentXml(renamed.bytes);
		expect(xml).toContain('<w:alias w:val="Town"/><w:tag w:val="Town"/>');
		expect(xml).toContain('<w:lock w:val="contentLocked"/>');
		const cleared = await setDocxContentControlProperties(renamed.bytes, city, {
			alias: '',
			lock: 'none',
		});
		const after = await documentXml(cleared.bytes);
		expect(after).not.toMatch(/<w:alias |<w:lock /u);
		expect(after).toContain('<w:tag w:val="Town"/>');
		await expect(
			setDocxContentControlProperties(bytes, city, { items: [{ display: 'x' }] }),
		).rejects.toThrow('Only a dropDownList or comboBox');
		await expect(setDocxContentControlProperties(bytes, 'tag:Nope', {})).rejects.toThrow(
			'No control has this tag',
		);

		const { bytes: doc, ids } = await docx([{ text: 'New' }], [{ text: '2026-12-09' }]);
		const list = await wrapDocxContentControl(doc, {
			level: 'inline',
			paragraphId: ids[0]!,
			firstRunIndex: 0,
			kind: 'comboBox',
			items: [{ display: 'New' }],
		});
		const date = await wrapDocxContentControl(list.bytes, {
			level: 'inline',
			paragraphId: ids[1]!,
			firstRunIndex: 0,
			kind: 'date',
		});
		let out = await setDocxContentControlProperties(date.bytes, list.id, {
			items: [{ display: 'New' }, { display: 'Closed', value: 'closed' }],
		});
		out = await setDocxContentControlProperties(out.bytes, date.id, { dateFormat: 'dd/MM/yyyy' });
		const { fields } = await listDocxFormFields(out.bytes);
		expect(fields[0]).toMatchObject({
			choices: [
				{ display: 'New', value: 'New' },
				{ display: 'Closed', value: 'closed' },
			],
		});
		expect(await documentXml(out.bytes)).toContain('<w:dateFormat w:val="dd/MM/yyyy"/>');
	});

	it('runs through the shared tool definitions', async () => {
		const { bytes, city } = await wrapped();
		const set = findAutomationTool('docx_set_content_control_properties');
		const unwrap = findAutomationTool('docx_unwrap_content_control');
		if (set?.kind !== 'edit' || unwrap?.kind !== 'edit') throw new Error('expected edit tools');
		const tagged = await set.run(bytes, { id: `control:${city}`, tag: 'Town' });
		expect(await documentXml(tagged.bytes!)).toContain('<w:tag w:val="Town"/>');
		const plain = await unwrap.run(tagged.bytes!, { id: 'tag:Town' });
		expect(await documentXml(plain.bytes!)).not.toContain('Town');
		await expect(set.run(bytes, { id: city, lock: 'open' })).rejects.toThrow(
			'Invalid docx_set_content_control_properties parameters',
		);
	});
});
