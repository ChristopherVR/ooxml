import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { createDocument, type Paragraph, type TextRun } from '../docx/model';
import { listMergeFields } from '../docx/mail-merge/list-fields';
import { loadDocx } from '../docx/parse';
import { saveDocx } from '../docx/save';
import { insertDocxField, removeDocxField } from './docx-fields';
import { findAutomationTool } from './tools/index';
import {
	PARAGRAPHS_FIELD_BODY,
	TABLE_FIELD_BODY,
	spanningFieldDocx,
} from '../docx/test-support/spanning-field-fixture';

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
describe('inserting a field', () => {
	it('splits the run and writes a fldSimple that takes its formatting', async () => {
		const { bytes, ids } = await docx([
			{ text: 'Dear ,', bold: true },
			{ text: ' welcome.', italic: true },
		]);
		const { bytes: out } = await insertDocxField(bytes, {
			paragraphId: ids[0]!,
			runIndex: 0,
			offset: 5,
			instruction: ' MERGEFIELD FirstName \\* MERGEFORMAT ',
		});
		const xml = await documentXml(out);
		expect(xml).toMatch(
			/<w:fldSimple w:instr=" MERGEFIELD FirstName \\\* MERGEFORMAT "><w:r><w:rPr><w:b\/>(<w:bCs\/>)?<\/w:rPr><w:t>«FirstName»<\/w:t><\/w:r><\/w:fldSimple>/u,
		);
		const [paragraph] = await paragraphs(out);
		expect(paragraph!.runs).toMatchObject([
			{ text: 'Dear ', bold: true },
			{
				text: '«FirstName»',
				bold: true,
				field: { instr: 'MERGEFIELD FirstName \\* MERGEFORMAT', simple: true },
			},
			{ text: ',', bold: true },
			{ text: ' welcome.', italic: true },
		]);
		expect(paragraph!.runs[0]!.field).toBeUndefined();
		expect(paragraph!.runs[2]!.field).toBeUndefined();
		const { model } = await loadDocx(out);
		expect(listMergeFields(model).fields).toMatchObject([{ name: 'FirstName', kind: 'simple' }]);
	});

	it('appends to an empty paragraph, with a result or as field markers without one', async () => {
		const { bytes, ids } = await docx([]);
		const merged = await insertDocxField(bytes, {
			paragraphId: ids[0]!,
			runIndex: 0,
			offset: 0,
			instruction: 'MERGEFIELD City',
			result: 'Seattle',
		});
		expect(await documentXml(merged.bytes)).toContain(
			'<w:fldSimple w:instr=" MERGEFIELD City "><w:r><w:t>Seattle</w:t></w:r></w:fldSimple>',
		);
		const [paragraph] = await paragraphs(merged.bytes);
		const { bytes: both } = await insertDocxField(merged.bytes, {
			paragraphId: paragraph!.id,
			runIndex: 1,
			offset: 0,
			instruction: 'IF 1 = 1 "Yes" "No"',
		});
		const xml = await documentXml(both);
		expect(xml).toContain('<w:fldChar w:fldCharType="begin"/>');
		expect(xml).toContain('<w:instrText xml:space="preserve"> IF 1 = 1 "Yes" "No" </w:instrText>');
		const [reloaded] = await paragraphs(both);
		expect(reloaded!.runs).toMatchObject([
			{ text: 'Seattle', field: { instr: 'MERGEFIELD City', simple: true } },
			{ fieldChar: 'begin' },
			{ fieldCode: ' IF 1 = 1 "Yes" "No" ' },
			{ fieldChar: 'separate' },
			// Saving calculates the result of an IF field, as Word does when it updates it.
			{ text: 'Yes', field: { instr: 'IF 1 = 1 "Yes" "No"' } },
			{ fieldChar: 'end' },
		]);
	});

	it('refuses runs that are not ordinary text, and bad positions', async () => {
		const { bytes, ids } = await docx([
			{ text: 'x', field: { instr: 'PAGE', simple: true } },
			{ text: 'link', link: { href: 'https://example.com/' } },
			{ text: 'abc' },
		]);
		const at = (runIndex: number, offset = 0, instruction = 'PAGE') =>
			insertDocxField(bytes, { paragraphId: ids[0]!, runIndex, offset, instruction });
		await expect(at(0)).rejects.toThrow('ordinary text runs');
		await expect(at(1)).rejects.toThrow('ordinary text runs');
		await expect(at(2, 4)).rejects.toThrow('from 0 to 3');
		await expect(at(2, 0, '  ')).rejects.toThrow('instruction is empty');
		await expect(at(4)).rejects.toThrow('does not exist');
		const emoji = await docx([{ text: 'a😀' }]);
		await expect(
			insertDocxField(emoji.bytes, {
				paragraphId: emoji.ids[0]!,
				runIndex: 0,
				offset: 2,
				instruction: 'PAGE',
			}),
		).rejects.toThrow('character position');
	});

	// Updating these makes Word read a file, reach a network path (a UNC path sends the user's
	// credentials) or start a program.
	it.each([
		['INCLUDETEXT', 'INCLUDETEXT "\\\\host\\share\\notes.docx"'],
		['INCLUDEPICTURE', 'INCLUDEPICTURE "http://example.com/picture.png" \\d'],
		['LINK', 'LINK Excel.Sheet.12 "C:\\data\\sales.xlsx" "Sheet1!R1C1" \\a'],
		['DDE', 'DDE Excel "C:\\data\\sales.xlsx" "R1C1"'],
		['DDEAUTO', 'DDEAUTO Excel "C:\\data\\sales.xlsx" "R1C1"'],
		// Older names Word 16 still reads as INCLUDETEXT and INCLUDEPICTURE.
		['INCLUDE', 'INCLUDE "\\\\host\\share\\notes.docx"'],
		['IMPORT', 'IMPORT "\\\\host\\share\\picture.png"'],
		// No result of their own: RD names a file Word reads, PRINT sends codes to the printer.
		['RD', 'RD "\\\\host\\share\\chapter.docx"'],
		['PRINT', 'PRINT "codes"'],
	])('refuses a %s field, whose result comes from outside the document', async (name, instr) => {
		const { bytes, ids } = await docx([{ text: 'See ' }]);
		const rest = instr.slice(name.length);
		// Word 16 reads the name in each of these spellings: any case, glued to its argument, in
		// quotes or after a backslash.
		const spellings = [
			instr,
			` ${instr.toLowerCase()} `,
			instr.replace(' "', '"'),
			`"${name}"${rest}`,
			`\\${instr}`,
			` "\\${name}"${rest}`,
		];
		for (const instruction of spellings)
			await expect(
				insertDocxField(bytes, { paragraphId: ids[0]!, runIndex: 0, offset: 4, instruction }),
			).rejects.toThrow('outside the document');
	});

	it('refuses a name quoted in part, as Word reads `"INCLUDE"TEXT` as INCLUDE', async () => {
		const { bytes, ids } = await docx([{ text: 'See ' }]);
		await expect(
			insertDocxField(bytes, {
				paragraphId: ids[0]!,
				runIndex: 0,
				offset: 4,
				instruction: '"INCLUDE"TEXT "\\\\host\\share\\notes.docx"',
			}),
		).rejects.toThrow('outside the document');
	});

	it('writes a field in a run of a rich text control, nested ones too, inside those controls', async () => {
		const control = (id: string, tag: string) => ({
			id,
			level: 'inline' as const,
			kind: 'richText' as const,
			tag,
		});
		const outer = control('7', 'Letter');
		const { bytes, ids } = await docx([
			{ text: 'Name: ' },
			{ text: 'Dear ,', contentControl: control('8', 'Person') },
			{ text: 'Hi .', contentControl: control('9', 'Inner'), outerContentControls: [outer] },
		]);
		const at = (input: Uint8Array, runIndex: number, offset: number) =>
			insertDocxField(input, {
				paragraphId: ids[0]!,
				runIndex,
				offset,
				instruction: 'MERGEFIELD FirstName',
			});
		const { bytes: out } = await at((await at(bytes, 2, 3)).bytes, 1, 5);
		const xml = await documentXml(out);
		const field =
			'<w:fldSimple w:instr=" MERGEFIELD FirstName "><w:r><w:t>«FirstName»</w:t></w:r></w:fldSimple>';
		expect(xml).toContain(
			`<w:sdtContent><w:r><w:t xml:space="preserve">Dear </w:t></w:r>${field}<w:r><w:t>,</w:t></w:r></w:sdtContent>`,
		);
		expect(xml).toMatch(
			new RegExp(
				`<w:tag w:val="Letter"/>.*<w:sdtContent><w:sdt>.*<w:tag w:val="Inner"/>.*<w:sdtContent><w:r><w:t xml:space="preserve">Hi </w:t></w:r>${field}<w:r><w:t>.</w:t></w:r></w:sdtContent></w:sdt></w:sdtContent>`,
				'u',
			),
		);
		const [paragraph] = await paragraphs(out);
		expect(
			paragraph!.runs.map((run) => [
				run.text,
				run.field?.instr,
				[...(run.outerContentControls ?? []), run.contentControl].map((item) => item?.tag),
			]),
		).toEqual([
			['Name: ', undefined, [undefined]],
			['Dear ', undefined, ['Person']],
			['«FirstName»', 'MERGEFIELD FirstName', ['Person']],
			[',', undefined, ['Person']],
			['Hi ', undefined, ['Letter', 'Inner']],
			['«FirstName»', 'MERGEFIELD FirstName', ['Letter', 'Inner']],
			['.', undefined, ['Letter', 'Inner']],
		]);
	});

	it('refuses a run of a plain text, list or date control, or of a locked one', async () => {
		const inline = { id: '7', level: 'inline' as const };
		const { bytes, ids } = await docx([
			{ text: 'Ada', contentControl: { ...inline, kind: 'text' } },
			{ text: 'Red', contentControl: { ...inline, id: '8', kind: 'dropDownList' } },
			{ text: 'Today', contentControl: { ...inline, id: '9', kind: 'date' } },
			{
				text: 'Fixed',
				contentControl: { ...inline, id: '10', kind: 'richText', lock: 'contentLocked' },
			},
		]);
		for (const runIndex of [0, 1, 2, 3])
			await expect(
				insertDocxField(bytes, { paragraphId: ids[0]!, runIndex, offset: 0, instruction: 'PAGE' }),
			).rejects.toThrow('ordinary text runs');
	});
});

describe('removing a field', () => {
	async function merged() {
		const { bytes, ids } = await docx([{ text: 'Dear , welcome.', bold: true }]);
		return insertDocxField(bytes, {
			paragraphId: ids[0]!,
			runIndex: 0,
			offset: 5,
			instruction: 'MERGEFIELD FirstName',
			result: 'Ada',
		});
	}

	it("keeps a simple field's result as plain text with its formatting", async () => {
		const input = (await merged()).bytes;
		const [field] = await paragraphs(input);
		const { bytes, instruction } = await removeDocxField(input, {
			paragraphId: field!.id,
			runIndex: 1,
		});
		expect(instruction).toBe('MERGEFIELD FirstName');
		expect(await documentXml(bytes)).not.toContain('fldSimple');
		const [paragraph] = await paragraphs(bytes);
		expect(paragraph!.runs.map((run) => run.text).join('')).toBe('Dear Ada, welcome.');
		expect(paragraph!.runs.every((run) => run.bold && !run.field)).toBe(true);
	});

	it('deletes a complex field whole, or keeps its result and the fields nested in it', async () => {
		const { bytes, ids } = await docx([
			{ text: 'A ' },
			{ text: '', fieldChar: 'begin' },
			{ text: '', fieldCode: ' IF 1 = 1 "Yes" "No" ' },
			{ text: '', fieldChar: 'separate' },
			{ text: 'Yes', field: { instr: 'IF 1 = 1 "Yes" "No"' } },
			{ text: '2', field: { instr: 'PAGE', simple: true } },
			{ text: '', fieldChar: 'end' },
			{ text: ' B' },
		]);
		const gone = await removeDocxField(bytes, {
			paragraphId: ids[0]!,
			runIndex: 2,
			keepResult: false,
		});
		const [deleted] = await paragraphs(gone.bytes);
		expect(deleted!.runs.map((run) => run.text).join('')).toBe('A  B');
		expect(await documentXml(gone.bytes)).not.toMatch(/fldChar|fldSimple|instrText/u);
		const kept = await removeDocxField(bytes, { paragraphId: ids[0]!, runIndex: 1 });
		const [unlinked] = await paragraphs(kept.bytes);
		expect(unlinked!.runs).toMatchObject([
			{ text: 'A ' },
			{ text: 'Yes' },
			{ text: '2', field: { instr: 'PAGE', simple: true } },
			{ text: ' B' },
		]);
		expect(unlinked!.runs[1]!.field).toBeUndefined();
		// The run of the nested PAGE field is that field's: it goes, the IF around it stays.
		const inner = await removeDocxField(bytes, { paragraphId: ids[0]!, runIndex: 5 });
		expect(await documentXml(inner.bytes)).toContain('<w:instrText xml:space="preserve"> IF 1 = 1');
		expect(await documentXml(inner.bytes)).not.toContain('fldSimple');
	});

	it('refuses a run outside any field', async () => {
		const { bytes, ids } = await docx([{ text: 'plain' }]);
		await expect(removeDocxField(bytes, { paragraphId: ids[0]!, runIndex: 0 })).rejects.toThrow(
			'No field holds this run',
		);
		await expect(removeDocxField(bytes, { paragraphId: 'missing', runIndex: 0 })).rejects.toThrow(
			'does not exist',
		);
	});

	it('runs through the shared tool definitions', async () => {
		const insert = findAutomationTool('docx_insert_field');
		const remove = findAutomationTool('docx_remove_field');
		if (insert?.kind !== 'edit' || remove?.kind !== 'edit') throw new Error('expected edit tools');
		const { bytes, ids } = await docx([{ text: 'Seattle' }]);
		const field = await insert.run(bytes, {
			paragraphId: ids[0],
			runIndex: 0,
			offset: 0,
			instruction: 'MERGEFIELD City',
		});
		expect(await documentXml(field.bytes!)).toContain('<w:t>«City»</w:t>');
		const removed = await remove.run(field.bytes!, { paragraphId: ids[0], runIndex: 0 });
		expect(await documentXml(removed.bytes!)).toContain(
			'<w:r><w:t>«City»</w:t></w:r><w:r><w:t>Seattle</w:t></w:r>',
		);
		await expect(remove.run(bytes, { paragraphId: ids[0], runIndex: -1 })).rejects.toThrow(
			'Invalid docx_remove_field parameters',
		);
		await expect(
			insert.run(bytes, {
				paragraphId: ids[0],
				runIndex: 0,
				offset: 0,
				instruction: 'INCLUDETEXT "notes.docx"',
			}),
		).rejects.toThrow('outside the document');
	});
});

describe('removing a field whose result spans blocks', () => {
	/** Each block's text, a table as its cells' texts. */
	const texts = async (bytes: Uint8Array) =>
		(await loadDocx(bytes)).model.blocks.map((block) =>
			block.type === 'paragraph'
				? block.runs.map((run) => run.text).join('')
				: block.rows.flatMap((row) => row.map((cell) => cell.paragraphs[0]!.runs[0]!.text)),
		);

	it('keeps a table result as plain content, reached from a cell, as Unlink does', async () => {
		const input = await spanningFieldDocx(TABLE_FIELD_BODY);
		const { bytes, instruction } = await removeDocxField(input, {
			paragraphId: 't2-r0c1p0',
			runIndex: 0,
		});
		expect(instruction).toBe('MERGEFIELD Summary');
		expect(await texts(bytes)).toEqual(['before', '', ['A', 'B', '1', '2'], '', 'after']);
		const xml = await documentXml(bytes);
		expect(xml).not.toMatch(/fldChar|instrText/u);
		const cells = (await loadDocx(bytes)).model.blocks[2]!;
		if (cells.type !== 'table') throw new Error('expected the table');
		for (const run of cells.rows.flat().map((cell) => cell.paragraphs[0]!.runs[0]!)) {
			expect(run.field).toBeUndefined();
			expect(run.fieldInstanceId).toBeUndefined();
		}
	});

	it('deletes a table result with its markers, leaving one paragraph', async () => {
		const { bytes } = await removeDocxField(await spanningFieldDocx(TABLE_FIELD_BODY), {
			paragraphId: 'p1',
			runIndex: 1,
			keepResult: false,
		});
		expect(await texts(bytes)).toEqual(['before', '', 'after']);
		expect(await documentXml(bytes)).not.toMatch(/<w:tbl>|fldChar|instrText/u);
	});

	it('keeps a result over paragraphs with the field nested in it, or joins the text around it', async () => {
		const input = await spanningFieldDocx(PARAGRAPHS_FIELD_BODY);
		const kept = await removeDocxField(input, { paragraphId: 'p2', runIndex: 0 });
		expect(kept.instruction).toBe('TOC \\o "1-1"');
		expect(await texts(kept.bytes)).toEqual(['before', 'Lead One', 'Two', 'Three 4 tail', 'after']);
		expect((await documentXml(kept.bytes)).match(/<w:instrText[^>]*>[^<]*</gu)).toEqual([
			'<w:instrText xml:space="preserve"> PAGE <',
		]);
		const gone = await removeDocxField(input, {
			paragraphId: 'p3',
			runIndex: 6,
			keepResult: false,
		});
		expect(await texts(gone.bytes)).toEqual(['before', 'Lead  tail', 'after']);
		expect(await documentXml(gone.bytes)).not.toMatch(/fldChar|instrText/u);
	});

	it('leaves a field that crosses a cell edge, a section end or a tracked change', async () => {
		const across = await spanningFieldDocx(
			TABLE_FIELD_BODY.replace(
				'<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>',
				'',
			).replace(
				'<w:t xml:space="preserve">2</w:t></w:r>',
				'<w:t xml:space="preserve">2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>',
			),
		);
		await expect(removeDocxField(across, { paragraphId: 'p1', runIndex: 0 })).rejects.toThrow(
			'different cells',
		);
		const section = await spanningFieldDocx(
			PARAGRAPHS_FIELD_BODY.replace(
				'<w:p><w:r><w:t xml:space="preserve">Two',
				'<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t xml:space="preserve">Two',
			),
		);
		await expect(
			removeDocxField(section, { paragraphId: 'p2', runIndex: 0, keepResult: false }),
		).rejects.toThrow('A section ends inside this field');
		const tracked = await spanningFieldDocx(
			TABLE_FIELD_BODY.replace(
				'<w:t xml:space="preserve">B</w:t></w:r>',
				'<w:t xml:space="preserve">B</w:t></w:r><w:ins w:id="1" w:author="A"><w:r><w:t>C</w:t></w:r></w:ins>',
			),
		);
		await expect(removeDocxField(tracked, { paragraphId: 'p1', runIndex: 0 })).rejects.toThrow(
			'tracked change',
		);
	});
});
