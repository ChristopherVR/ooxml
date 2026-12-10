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
import { insertDocxParagraph } from './docx-paragraphs';
import { findAutomationTool } from './tools/index';
import { stripTags } from '../test-support/markup';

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

	it('wraps a table row in a row control, as a repeated list row is', async () => {
		const cell = (text: string) => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
		const row = (...texts: string[]) => `<w:tr>${texts.map(cell).join('')}</w:tr>`;
		const table = (...rows: string[]) =>
			`<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
		const zip = await JSZip.loadAsync(await saveDocx(createDocument()));
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${WORD_NS}"><w:body><w:p/>${table(row('Item', 'Price'), row('Name', 'Cost'), row('Total', 'Sum'))}<w:sectPr/></w:body></w:document>`,
		);
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		const [, body] = (await loadDocx(bytes)).model.blocks;
		if (body?.type !== 'table') throw new Error('expected a table');
		const at = (r: number, c = 0) => body.rows[r]![c]!.paragraphs[0]!.id;
		const { bytes: out, id } = await wrapDocxContentControl(bytes, {
			level: 'row',
			paragraphId: at(1, 1),
			tag: 'Items',
			alias: 'Items',
		});
		const xml = await documentXml(out);
		expect(xml.match(/<w:sdt>/gu)).toHaveLength(1);
		expect(xml).toMatch(
			new RegExp(
				`<w:t>Price</w:t></w:r></w:p></w:tc></w:tr><w:sdt><w:sdtPr><w:alias w:val="Items"/><w:tag w:val="Items"/><w:id w:val="${id}"/>(<w:richText/>)?</w:sdtPr><w:sdtContent><w:tr>.*?<w:t>Name</w:t>.*?</w:tr></w:sdtContent></w:sdt><w:tr>.*?<w:t>Total</w:t>`,
				'u',
			),
		);
		const reloaded = (await loadDocx(out)).model.blocks[1];
		if (reloaded?.type !== 'table') throw new Error('expected a table');
		expect(reloaded.rowProperties?.map((r) => r.contentControl?.tag)).toEqual([
			undefined,
			'Items',
			undefined,
		]);
		expect(reloaded.rowProperties?.[1]?.contentControl).toMatchObject({
			id,
			level: 'row',
			kind: 'richText',
		});
		const unwrapped = await unwrapDocxContentControl(out, 'tag:Items');
		expect(await documentXml(unwrapped.bytes)).not.toContain('<w:sdt>');
		const wrap = (bytesIn: Uint8Array, extra: object) =>
			wrapDocxContentControl(bytesIn, { level: 'row', paragraphId: at(1), ...extra });
		await expect(wrap(bytes, { lastParagraphId: at(2) })).rejects.toThrow('one row');
		await expect(wrap(bytes, { firstRunIndex: 0 })).rejects.toThrow('one row');
		await expect(wrap(bytes, { kind: 'text' })).rejects.toThrow('rich text');
		await expect(wrap(bytes, { paragraphId: 'p0' })).rejects.toThrow('cell of a body table');
		await expect(wrap(out, {})).rejects.toThrow('already in a content control');
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${WORD_NS}"><w:body><w:p/><w:sdt><w:sdtPr><w:lock w:val="contentLocked"/><w:id w:val="5"/></w:sdtPr><w:sdtContent>${table(row('Item', 'Price'), row('Name', 'Cost'))}</w:sdtContent></w:sdt><w:p/><w:sectPr/></w:body></w:document>`,
		);
		const locked = await zip.generateAsync({ type: 'uint8array' });
		await expect(wrap(locked, {})).rejects.toThrow('content is locked');
	});

	it('refuses fields and kinds that do not fit the passage', async () => {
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
		const block = (extra: object) =>
			wrapDocxContentControl(bytes, { level: 'block', paragraphId: ids[1]!, ...extra });
		await expect(block({ kind: 'date' })).rejects.toThrow('rich text');
		await expect(block({ lastParagraphId: ids[0]! })).rejects.toThrow('at or after');
	});

	it('nests a control inside the controls a passage is in and around those it holds', async () => {
		const start = await docx(
			[{ text: 'Ship to ' }, { text: 'Main Street, ' }, { text: 'Seattle' }, { text: ' today.' }],
			[{ text: 'One' }],
			[{ text: 'Two' }],
		);
		let bytes = start.bytes;
		const wrap = async (extra: object) => {
			const result = await wrapDocxContentControl(bytes, {
				level: 'inline',
				paragraphId: start.ids[0]!,
				...extra,
			});
			bytes = result.bytes;
			return result.id;
		};
		const address = await wrap({ firstRunIndex: 1, lastRunIndex: 2, tag: 'Address' });
		const city = await wrap({ firstRunIndex: 2, kind: 'text', tag: 'City' });
		await expect(wrap({ firstRunIndex: 0, lastRunIndex: 1 })).rejects.toThrow(
			'cuts a content control',
		);
		await expect(wrap({ firstRunIndex: 2, tag: 'Inner' })).rejects.toThrow(
			'Only a rich text or group control holds another control',
		);
		await expect(wrap({ firstRunIndex: 1, lastRunIndex: 2, kind: 'text' })).rejects.toThrow(
			'Only a rich text control holds other controls',
		);
		const outer = await wrap({ firstRunIndex: 0, lastRunIndex: 3, tag: 'Outer' });
		const [paragraph] = await paragraphs(bytes);
		expect(
			paragraph!.runs.map((run) => [
				run.text,
				...(run.outerContentControls ?? []).map((control) => control.id),
				run.contentControl?.id,
			]),
		).toEqual([
			['Ship to ', outer],
			['Main Street, ', outer, address],
			['Seattle', outer, address, city],
			[' today.', outer],
		]);
		const tags = (await documentXml(bytes)).match(/<w:tag w:val="\w+"\/>|<\/w:sdt>|>[^<]+</gu);
		expect(tags?.join('')).toBe(
			'<w:tag w:val="Outer"/>>Ship to <<w:tag w:val="Address"/>>Main Street, <' +
				'<w:tag w:val="City"/>>Seattle<</w:sdt></w:sdt>> today.<</w:sdt>>One<>Two<',
		);

		const block = async (extra: object) => {
			const result = await wrapDocxContentControl(bytes, {
				level: 'block',
				paragraphId: start.ids[1]!,
				...extra,
			});
			bytes = result.bytes;
			return result.id;
		};
		const section = await block({ lastParagraphId: start.ids[2]!, tag: 'Section' });
		const condition = await block({ tag: 'Condition' });
		await expect(
			wrapDocxContentControl(bytes, {
				level: 'block',
				paragraphId: start.ids[0]!,
				lastParagraphId: start.ids[1]!,
			}),
		).rejects.toThrow('cuts a content control');
		const around = await block({ lastParagraphId: start.ids[2]!, tag: 'Group' });
		const [, one, two] = await paragraphs(bytes);
		const chain = (paragraph: Paragraph) =>
			[...(paragraph.outerContentControls ?? []), paragraph.contentControl].map((c) => c?.id);
		expect([chain(one!), chain(two!)]).toEqual([
			[section, around, condition],
			[section, around],
		]);
		expect(
			(await documentXml(bytes)).match(/<w:tag w:val="\w+"\/>|<\/w:sdt>|>[^<]+</gu)?.join(''),
		).toContain(
			'<w:tag w:val="Section"/><w:tag w:val="Group"/><w:tag w:val="Condition"/>>One<</w:sdt>>Two<</w:sdt></w:sdt>',
		);
	});

	it('nests nothing inside a control whose content is locked', async () => {
		const start = await docx([{ text: 'Fixed ' }, { text: 'terms' }], [{ text: 'One' }]);
		const wrap = (bytes: Uint8Array, extra: object) =>
			wrapDocxContentControl(bytes, { paragraphId: start.ids[0]!, ...extra } as never);
		for (const lock of ['contentLocked', 'sdtContentLocked'] as const) {
			const inline = await wrap(start.bytes, {
				level: 'inline',
				firstRunIndex: 0,
				lastRunIndex: 1,
				lock,
			});
			await expect(wrap(inline.bytes, { level: 'inline', firstRunIndex: 1 })).rejects.toThrow(
				'content is locked',
			);
			const block = await wrap(start.bytes, {
				level: 'block',
				lastParagraphId: start.ids[1],
				lock,
			});
			await expect(wrap(block.bytes, { level: 'block' })).rejects.toThrow('content is locked');
		}
		// A control only its removal is locked against still takes one inside it.
		const locked = await wrap(start.bytes, {
			level: 'inline',
			firstRunIndex: 0,
			lastRunIndex: 1,
			lock: 'sdtLocked',
		});
		await expect(wrap(locked.bytes, { level: 'inline', firstRunIndex: 1 })).resolves.toMatchObject({
			id: expect.any(String),
		});
	});

	it('wraps a paragraph added in a block control, inside that control', async () => {
		const start = await docx([{ text: 'One' }], [{ text: 'Two' }]);
		let { bytes } = await wrapDocxContentControl(start.bytes, {
			level: 'block',
			paragraphId: start.ids[0]!,
			lastParagraphId: start.ids[1]!,
			tag: 'Section',
		});
		// A paragraph added after the last one takes its controls, as pressing Enter does.
		const added = await insertDocxParagraph(bytes, {
			paragraphId: start.ids[1]!,
			position: 'after',
			text: 'Added',
		});
		({ bytes } = await wrapDocxContentControl(added.bytes, {
			level: 'block',
			paragraphId: added.id!,
			tag: 'Condition',
		}));
		const tags = (await documentXml(bytes)).match(/<w:tag w:val="\w+"\/>|<\/w:sdt>|>[^<]+</gu);
		expect(tags?.join('')).toBe(
			'<w:tag w:val="Section"/>>One<>Two<<w:tag w:val="Condition"/>>Added<</w:sdt></w:sdt>',
		);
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
				stripTags(
					content
						.replace(/<w:fldSimple w:instr="([^"]*)">/gu, '{S$1:')
						.replace(/<w:fldChar w:fldCharType="(\w+)"\/>/gu, '{$1}')
						.replace(/<w:instrText[^>]*>([^<]*)<\/w:instrText>/gu, '$1')
						.replace(/<w:t[^>]*>([^<]*)<\/w:t>/gu, '$1')
						.replace(/<\/w:fldSimple>/gu, '}'),
				),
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
