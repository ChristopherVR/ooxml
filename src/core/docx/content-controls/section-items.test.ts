// Items of a repeating section added and deleted. What a new item holds was measured in Word
// 16.0.20625 through COM (RepeatingSectionItems.InsertItemBefore, InsertItemAfter and Delete) on
// documents like these:
// - text outside the controls in the item is copied, and the innermost controls are emptied: text,
//   rich text (several paragraphs become one), list and date show their placeholder, a check box
//   is cleared, a picture control shows the placeholder picture, whatever lock each has;
// - a control that holds another keeps its text, and a nested section keeps its first item only;
// - every copied control has a new id, the bookmark stays once and a note is copied with its
//   reference;
// - `w15:doNotAllowInsertDeleteSection` refuses both, a content lock and a locked control in the
//   item refuse the deletion, and nothing is tracked (this editor refuses while tracking).
import { describe, expect, it } from 'vitest';
import type { Block, DocumentModel, Paragraph, Table } from '../model';
import { documentParagraphs } from '../cell-blocks';
import { placeholderPicture, placeholderPicturePng } from './picture-placeholder';
import { editSectionItem, type SectionItemEdit, type SectionItemResult } from './section-items';
import {
	cell,
	item,
	paragraph,
	run,
	saveAndReload,
	sdt,
	section,
	table,
	template,
} from './test-fixture';
import { insertRepeatingSection } from './wrap-section';

const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const p = (text: string) => paragraph(run(text));
const one = (content: string, extra = '') => sdt(undefined, content, item + extra);
const sectionWith = (inside: string) =>
	`<w15:repeatingSection xmlns:w15="${W15}">${inside}</w15:repeatingSection>`;
const after = p('After');

const textOf = (blocks: readonly Block[]) =>
	documentParagraphs(blocks).map((block) => block.runs.map((r) => r.text).join(''));
const idOf = (blocks: readonly Block[], text: string): string =>
	documentParagraphs(blocks).find((block) =>
		block.runs
			.map((r) => r.text)
			.join('')
			.includes(text),
	)!.id;
function edit(model: DocumentModel, text: string, how: SectionItemEdit): DocumentModel {
	const result = editSectionItem(model, model.blocks, idOf(model.blocks, text), how, {
		body: true,
		placeholderPicture: placeholderPicture('word/media/empty.png'),
	}) as SectionItemResult;
	expect(result).toBeTypeOf('object');
	const { blocks, footnotes, endnotes } = result;
	return { ...model, blocks, ...(footnotes && { footnotes }), ...(endnotes && { endnotes }) };
}
const refusal = (model: DocumentModel, text: string, how: SectionItemEdit) =>
	editSectionItem(model, model.blocks, idOf(model.blocks, text), how, { body: true });
const controlIds = (xml: string) =>
	[...xml.matchAll(/<w:sdtPr\b.*?<w:id w:val="(-?\d+)"/gs)].map((match) => match[1]);
const unique = (ids: readonly unknown[]) => expect(new Set(ids).size).toBe(ids.length);

describe('items of a repeating section', () => {
	it('adds items before and after in the same section, with ids of their own', async () => {
		const loaded = await template(sdt('people', one(p('Ada')) + one(p('Bob')), section) + after);
		const model = edit(edit(loaded.model, 'Ada', 'after'), 'Bob', 'before');
		expect(textOf(model.blocks)).toEqual(['Ada', 'Ada', 'Bob', 'Bob', 'After']);
		const { xml, model: again } = await saveAndReload(loaded, model);
		expect(xml.match(/<w15:repeatingSection\b/g)).toHaveLength(1);
		expect(xml.match(/<w15:repeatingSectionItem\b/g)).toHaveLength(4);
		const ids = controlIds(xml);
		expect(ids).toHaveLength(5);
		unique(ids);
		expect(xml.indexOf('After')).toBeGreaterThan(xml.lastIndexOf('</w:sdt>'));
		expect(textOf(again.blocks)).toEqual(textOf(model.blocks));
	});

	it('deletes an item, never the last', async () => {
		const loaded = await template(sdt('people', one(p('Ada')) + one(p('Bob')), section) + after);
		const model = edit(loaded.model, 'Ada', 'delete');
		expect(textOf(model.blocks)).toEqual(['Bob', 'After']);
		expect(refusal(model, 'Bob', 'delete')).toBe('last');
		const { xml } = await saveAndReload(loaded, model);
		expect(xml.match(/<w15:repeatingSectionItem\b/g)).toHaveLength(1);
	});

	it('empties the innermost controls of a new item as Word does', async () => {
		const box = `<w14:checkbox xmlns:w14="${W14}"><w14:checked w14:val="1"/></w14:checkbox>`;
		const inline = (kind: string, text: string) => sdt(undefined, run(text), kind);
		const content =
			paragraph(run('Name: ') + inline('<w:text/>', 'Ada')) +
			paragraph(inline(box, '☒') + run(' member')) +
			paragraph(
				inline(
					'<w:dropDownList><w:listItem w:displayText="Red" w:value="r"/></w:dropDownList>',
					'Red',
				),
			) +
			paragraph(
				inline(
					'<w:lock w:val="sdtContentLocked"/><w:date w:fullDate="2026-01-02T00:00:00Z"><w:dateFormat w:val="M/d/yyyy"/></w:date>',
					'1/2/2026',
				),
			) +
			sdt(undefined, p('First line') + p('Second line')) +
			sdt(undefined, paragraph(run('Outer ') + inline('<w:text/>', 'inner')));
		const loaded = await template(sdt(undefined, one(content), section) + after);
		const model = edit(loaded.model, 'Name', 'after');
		expect(textOf(model.blocks).slice(7)).toEqual([
			'Name: Click or tap here to enter text.',
			'☐ member',
			'Choose an item.',
			'Click or tap to enter a date.',
			'Click or tap here to enter text.',
			'Outer Click or tap here to enter text.',
			'After',
		]);
		const { xml } = await saveAndReload(loaded, model);
		expect(xml.match(/<w:showingPlcHdr\/>/g)).toHaveLength(5);
		// The date of the emptied picker is gone; the original's stays, and both locks.
		expect(xml.match(/w:fullDate=/g)).toHaveLength(1);
		expect(xml.match(/sdtContentLocked/g)).toHaveLength(2);
		unique(controlIds(xml));
	});

	it('keeps the first item of a nested section, under a section of its own', async () => {
		const nested = sdt('inner', one(p('In one')) + one(p('In two')), section);
		const loaded = await template(sdt('outer', one(p('Outer') + nested), section) + after);
		const model = edit(loaded.model, 'Outer', 'after');
		expect(textOf(model.blocks)).toEqual(['Outer', 'In one', 'In two', 'Outer', 'In one', 'After']);
		const { xml } = await saveAndReload(loaded, model);
		expect(xml.match(/<w15:repeatingSection\b/g)).toHaveLength(3);
		unique(controlIds(xml));
		// Inside the nested section, its own item repeats.
		const inner = edit(loaded.model, 'In two', 'after');
		expect(textOf(inner.blocks)).toEqual(['Outer', 'In one', 'In two', 'In two', 'After']);
		const saved = await saveAndReload(loaded, inner);
		expect(saved.xml.match(/<w15:repeatingSection\b/g)).toHaveLength(2);
		expect(saved.xml.match(/<w15:repeatingSectionItem\b/g)).toHaveLength(4);
	});

	it('repeats the rows of a table section and deletes them', async () => {
		const row = (text: string) =>
			`<w:tr>${cell(p(text))}${cell(paragraph(sdt(undefined, run('1'), '<w:text/>')))}</w:tr>`;
		const loaded = await template(
			table(
				`<w:tr>${cell(p('Head'))}${cell(p('Qty'))}</w:tr>${sdt('rows', one(row('Tea')) + one(row('Milk')), section)}`,
			) + after,
		);
		const added = edit(loaded.model, 'Tea', 'after');
		expect((added.blocks[0] as Table).rows).toHaveLength(4);
		const { xml } = await saveAndReload(loaded, added);
		expect(xml.match(/<w15:repeatingSection\b/g)).toHaveLength(1);
		expect(xml.match(/<w15:repeatingSectionItem\b/g)).toHaveLength(3);
		unique(controlIds(xml));
		const deleted = edit(added, 'Milk', 'delete');
		expect((deleted.blocks[0] as Table).rows).toHaveLength(3);
		expect((await saveAndReload(loaded, deleted)).xml).not.toContain('Milk');
	});

	it('refuses rows that a merged cell runs out of', async () => {
		const merged = (text: string, merge: string) =>
			`<w:tr>${cell(p(text), merge)}${cell(p(`${text} b`))}</w:tr>`;
		const loaded = await template(
			table(
				sdt(
					'rows',
					one(merged('Top', '<w:vMerge w:val="restart"/>')) + one(merged('Low', '<w:vMerge/>')),
					section,
				),
			) + after,
		);
		expect(refusal(loaded.model, 'Top b', 'after')).toBe('merged');
		expect(refusal(loaded.model, 'Low b', 'delete')).toBe('merged');
	});

	it('repeats inside a table cell', async () => {
		const inCell = sdt(undefined, one(p('In cell')), section) + p('tail');
		const loaded = await template(table(`<w:tr>${cell(inCell)}${cell(p('b'))}</w:tr>`) + after);
		const model = edit(loaded.model, 'In cell', 'before');
		expect(textOf(model.blocks)).toEqual(['In cell', 'In cell', 'tail', 'b', 'After']);
		const { xml } = await saveAndReload(loaded, model);
		expect(xml.match(/<w15:repeatingSectionItem\b/g)).toHaveLength(2);
		expect(xml.match(/<w15:repeatingSection\b/g)).toHaveLength(1);
	});

	it('refuses a cell that also holds a table, which cannot be saved with it', async () => {
		const inner = table(`<w:tr>${cell(p('inner'))}${cell(p('b'))}</w:tr>`);
		const inCell = sdt(undefined, one(p('Ada')) + one(p('Bob')), section);
		const load = async (content: string) =>
			(await template(table(`<w:tr>${cell(content)}${cell(p('b'))}</w:tr>`) + after)).model;
		const model = await load(inCell + inner + p('tail'));
		expect(textOf(model.blocks)).toEqual(['Ada', 'Bob', 'inner', 'b', 'tail', 'b', 'After']);
		for (const how of ['before', 'after', 'delete'] as const)
			expect(refusal(model, 'Ada', how)).toBe('nested');
		const around = await load(p('head') + inner + p('tail'));
		const [head, tail] = ['head', 'tail'].map((text) => idOf(around.blocks, text));
		expect(insertRepeatingSection(around, around.blocks, head!, tail!)).toBe('nested');
		expect(insertRepeatingSection(around, around.blocks, tail!, tail!)).toBeTypeOf('object');
		// A section around the rows of the table in the cell is not in that cell's own blocks.
		const rows = (text: string) => `<w:tr>${cell(p(text))}${cell(p('b'))}</w:tr>`;
		const deep = await load(
			table(sdt(undefined, one(rows('Tea')) + one(rows('Milk')), section)) + p('tail'),
		);
		expect(refusal(deep, 'Tea', 'after')).toBeTypeOf('object');
	});

	it('refuses an item that holds a table in a cell, and rows of a table with such a cell', async () => {
		const inner = table(`<w:tr>${cell(p('inner'))}${cell(p('b'))}</w:tr>`);
		const inCell = sdt(undefined, one(p('Ada') + inner + p('x')) + one(p('Bob')), section);
		const loaded = await template(table(`<w:tr>${cell(inCell)}${cell(p('b'))}</w:tr>`) + after);
		for (const how of ['before', 'after', 'delete'] as const)
			for (const text of ['Ada', 'Bob']) expect(refusal(loaded.model, text, how)).toBe('nested');
		const rows = (text: string, content = '') =>
			`<w:tr>${cell(p(text) + content + p('e'))}${cell(p('b'))}</w:tr>`;
		const held = await template(
			table(
				sdt(undefined, one(rows('Tea')) + one(rows('Milk')), section) +
					rows('Sum', sdt(undefined, inner)),
			) + after,
		);
		for (const how of ['before', 'after', 'delete'] as const)
			expect(refusal(held.model, 'Tea', how)).toBe('table');
	});

	it('reads, edits and saves a table that a control in a cell holds', async () => {
		const inner = table(`<w:tr>${cell(p('inner'))}${cell(p('b'))}</w:tr>`);
		const loaded = await template(
			table(
				`<w:tr>${cell(p('Ada') + sdt('held', p('in') + inner) + p('x'))}${cell(p('b'))}</w:tr>`,
			) + after,
		);
		const { model } = loaded;
		expect(textOf(model.blocks)).toEqual(['Ada', 'in', 'inner', 'b', 'x', 'b', 'After']);
		const held = (model.blocks[0] as Table).rows[0]![0]!.sourceBlocks!;
		expect(held.map((block) => block.contentControl?.tag)).toEqual([
			undefined,
			'held',
			'held',
			undefined,
		]);
		(held[2] as Table).rows[0]![0]!.paragraphs[0]!.runs[0]!.text = 'typed';
		const { xml, model: again } = await saveAndReload(loaded, model);
		expect(textOf(again.blocks)).toEqual(['Ada', 'in', 'typed', 'b', 'x', 'b', 'After']);
		expect(xml.match(/<w:sdt>/g)).toHaveLength(1);
		expect(xml).toMatch(
			/<w:sdtContent>(?:(?!<\/w:sdtContent>).)*typed.*?<\/w:tbl><\/w:sdtContent>/s,
		);
	});

	it('honours the section, its locks and the locks in the item', async () => {
		const two = one(p('Ada')) + one(p('Bob'));
		const load = async (body: string) => (await template(body + after)).model;
		const fixed = await load(
			sdt(undefined, two, sectionWith('<w15:doNotAllowInsertDeleteSection w:val="1"/>')),
		);
		expect(refusal(fixed, 'Ada', 'after')).toBe('fixed');
		expect(refusal(fixed, 'Ada', 'delete')).toBe('fixed');
		const open = await load(
			sdt(undefined, two, sectionWith('<w15:doNotAllowInsertDeleteSection w:val="0"/>')),
		);
		expect(refusal(open, 'Ada', 'after')).toBeTypeOf('object');
		const contents = await load(sdt(undefined, two, `<w:lock w:val="contentLocked"/>${section}`));
		expect(refusal(contents, 'Ada', 'after')).toBeTypeOf('object');
		expect(refusal(contents, 'Ada', 'delete')).toBe('locked');
		const kept = paragraph(sdt(undefined, run('Kept'), '<w:lock w:val="sdtLocked"/><w:text/>'));
		const inner = await load(sdt(undefined, one(kept) + one(p('Bob')), section));
		expect(refusal(inner, 'Kept', 'delete')).toBe('locked');
		expect(refusal(inner, 'Kept', 'after')).toBeTypeOf('object');
		const around = await load(
			sdt(undefined, sdt(undefined, two, section), '<w:lock w:val="sdtContentLocked"/>'),
		);
		expect(refusal(around, 'Ada', 'after')).toBe('locked');
		expect(
			editSectionItem(around, around.blocks, idOf(around.blocks, 'After'), 'after'),
		).toBeUndefined();
	});

	it('copies no bookmark or comment and a note as a note of its own', async () => {
		const rels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
		const loaded = await template(
			sdt(
				undefined,
				one(
					paragraph(
						`<w:bookmarkStart w:id="0" w:name="mark"/>${run('Ada')}<w:bookmarkEnd w:id="0"/><w:commentRangeStart w:id="5"/>${run(' said')}<w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r><w:r><w:footnoteReference w:id="1"/></w:r>`,
					),
				),
				section,
			) + after,
			{
				'word/comments.xml': `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="5" w:author="A"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment></w:comments>`,
				'word/footnotes.xml': `<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="1"><w:p><w:r><w:t>Foot</w:t></w:r><w:sdt><w:sdtPr><w:id w:val="77"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>in</w:t></w:r></w:sdtContent></w:sdt></w:p></w:footnote></w:footnotes>`,
				'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rels}/comments" Target="comments.xml"/><Relationship Id="rId2" Type="${rels}/footnotes" Target="footnotes.xml"/></Relationships>`,
			},
		);
		expect(loaded.model.footnotes).toHaveLength(1);
		const model = edit(loaded.model, 'Ada', 'after');
		expect(model.footnotes?.map((note) => note.id)).toEqual(['1', '2']);
		const controls = model.footnotes!.flatMap(({ blocks }) =>
			blocks.flatMap((block) =>
				block.type === 'paragraph' ? block.runs.flatMap((run) => run.contentControl?.id ?? []) : [],
			),
		);
		expect(controls[0]).toBe('77');
		expect(new Set(controls).size).toBe(2);
		const { xml } = await saveAndReload(loaded, model);
		expect(xml.match(/<w:bookmarkStart\b/g)).toHaveLength(1);
		expect(xml.match(/<w:commentRangeStart\b/g)).toHaveLength(1);
		expect([...xml.matchAll(/<w:footnoteReference w:id="(\d+)"/g)].map((m) => m[1])).toEqual([
			'1',
			'2',
		]);
	});

	it('copies the text as it stands when the item has pending revisions', async () => {
		const loaded = await template(
			sdt(
				undefined,
				one(
					paragraph(
						`${run('Kept ')}<w:ins w:id="7" w:author="A">${run('new')}</w:ins><w:del w:id="8" w:author="A"><w:r><w:delText>old</w:delText></w:r></w:del>`,
					),
				),
				section,
			) + after,
		);
		const model = edit(loaded.model, 'Kept', 'after');
		expect(textOf(model.blocks)[1]).toBe('Kept new');
		const { xml } = await saveAndReload(loaded, model);
		expect(xml.match(/<w:ins\b/g)).toHaveLength(1);
		expect(xml.match(/<w:del\b/g)).toHaveLength(1);
	});

	it('leaves every block outside the section as it was', async () => {
		const loaded = await template(p('Before') + sdt(undefined, one(p('Ada')), section) + after);
		const model = edit(loaded.model, 'Ada', 'after');
		expect(model.blocks[0]).toBe(loaded.model.blocks[0]);
		expect(model.blocks[1]).toBe(loaded.model.blocks[1]);
		expect(model.blocks.at(-1)).toBe(loaded.model.blocks.at(-1));
	});
});

describe('a new repeating section', () => {
	const wrap = (model: DocumentModel, from: string, to: string) =>
		insertRepeatingSection(model, model.blocks, idOf(model.blocks, from), idOf(model.blocks, to));

	it('puts the selected paragraphs in one item, as Word 16 does', async () => {
		const loaded = await template(p('One') + p('Two') + after);
		const blocks = wrap(loaded.model, 'One', 'Two') as Block[];
		const { xml } = await saveAndReload(loaded, { ...loaded.model, blocks });
		expect(xml.replace(/ xmlns:\w+="[^"]*"/g, '')).toMatch(
			/<w:sdt><w:sdtPr><w:id w:val="\d+"\/><w15:repeatingSection\/><\/w:sdtPr><w:sdtContent><w:sdt><w:sdtPr><w:id w:val="\d+"\/><w15:repeatingSectionItem\/><\/w:sdtPr><w:sdtContent><w:p>.*One.*Two.*<\/w:p><\/w:sdtContent><\/w:sdt><\/w:sdtContent><\/w:sdt><w:p>.*After/,
		);
	});

	it('puts the selected rows in one item', async () => {
		const row = (text: string) => `<w:tr>${cell(p(`${text} a`))}${cell(p(`${text} b`))}</w:tr>`;
		const loaded = await template(table(row('r1') + row('r2') + row('r3')) + after);
		const blocks = wrap(loaded.model, 'r1 a', 'r2 b') as Block[];
		const { xml } = await saveAndReload(loaded, { ...loaded.model, blocks });
		expect(xml).toMatch(/<w:sdtContent><w:tr\b.*r2 b.*<\/w:tr><\/w:sdtContent>/);
		expect(xml.indexOf('r3 a')).toBeGreaterThan(xml.lastIndexOf('</w:sdt>'));
	});

	it('goes inside the controls around the selection, not across them', async () => {
		const loaded = await template(p('One') + sdt('box', p('Two') + p('Three')) + after);
		expect(wrap(loaded.model, 'One', 'Two')).toBe('crossing');
		const blocks = wrap(loaded.model, 'Two', 'Two') as Block[];
		const second = blocks[1] as Paragraph;
		expect([...second.outerContentControls!, second.contentControl!].map((c) => c.kind)).toEqual([
			'richText',
			'repeatingSection',
			'repeatingSectionItem',
		]);
		const { xml } = await saveAndReload(loaded, { ...loaded.model, blocks });
		expect(xml.match(/<w:tag w:val="box"\/>/g)).toHaveLength(1);
		const locked = await template(sdt('box', p('Two'), '<w:lock w:val="contentLocked"/>') + after);
		expect(wrap(locked.model, 'Two', 'Two')).toBe('locked');
	});
});

it('draws a picture placeholder Word reads as a PNG', () => {
	expect([...placeholderPicturePng().slice(0, 4)]).toEqual([0x89, 0x50, 0x4e, 0x47]);
});
