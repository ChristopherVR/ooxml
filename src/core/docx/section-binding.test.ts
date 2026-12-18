// Items of a repeating section bound to custom XML. Measured in Word 16.0.20625: an item added
// after the first of two puts `<person id=""><name/><note/></person>` between their nodes and
// renumbers the bindings of the items after it; a deleted item takes its node with it.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editSectionItem, type SectionItemEdit } from './content-controls/section-items';
import { loadDocx, type DocumentModel, type Paragraph } from './index';
import { documentParagraphs } from './cell-blocks';
import { WORD_NS } from './xml';

const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const STORE = '{11111111-2222-3333-4444-555555555555}';
const PEOPLE = (people: string) =>
	`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><people xmlns="urn:p">${people}</people>`;
const person = (id: number, name: string) =>
	`<person id="${id}"><name>${name}</name><note>n${id}</note></person>`;
const PROPS = `<ds:datastoreItem ds:itemID="${STORE}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>`;
const bind = (tag: string, xpath: string) =>
	`<${tag}:dataBinding w:prefixMappings="xmlns:ns0='urn:p'" w:xpath="${xpath}" w:storeItemID="${STORE}"/>`;
const PATH = '/ns0:people[1]/ns0:person';
const p = (inner: string) => `<w:p>${inner}</w:p>`;
const r = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const sdt = (id: number, pr: string, content: string) =>
	`<w:sdt><w:sdtPr><w:id w:val="${id}"/>${pr}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const nameControl = (id: number, index: number, name: string) =>
	sdt(id, `${bind('w', `${PATH}[${index}]/ns0:name[1]`)}<w:text/>`, r(name));
const item = (id: number, content: string) => sdt(id, '<w15:repeatingSectionItem/>', content);
const section = (items: string, xpath = PATH) =>
	sdt(1, `${bind('w15', xpath)}<w15:repeatingSection/>`, items);
const names = ['Ada', 'Bob'];
const blockItems = names
	.map((name, i) => item(10 + i, p(nameControl(20 + i, i + 1, name))))
	.join('');

async function load(body: string, data = names.map((name, i) => person(i + 1, name)).join('')) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}" xmlns:w15="${W15}"><w:body>${body}${p(r('After'))}</w:body></w:document>`,
	);
	zip.file('customXml/item1.xml', PEOPLE(data));
	zip.file('customXml/itemProps1.xml', PROPS);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}
const paragraphWith = (model: DocumentModel, text: string): Paragraph =>
	documentParagraphs(model.blocks).find((block) =>
		block.runs.some((run) => run.text.includes(text)),
	)!;
function edit(model: DocumentModel, text: string, how: SectionItemEdit) {
	const result = editSectionItem(model, model.blocks, paragraphWith(model, text).id, how, {
		body: true,
	});
	if (typeof result !== 'object') throw new Error(String(result));
	return { ...model, blocks: result.blocks };
}
async function parts(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	const read = (name: string) => zip.file(name)!.async('string');
	const xml = await read('word/document.xml');
	return {
		data: (await read('customXml/item1.xml')).replace(/^.*?<people[^>]*>|<\/people>$/g, ''),
		paths: [...xml.matchAll(/w:xpath="([^"]*)"/g)].map((match) => match[1]),
	};
}

describe('bound repeating sections', () => {
	it('adds an empty node for a new item and renumbers the bindings after it', async () => {
		const loaded = await load(section(blockItems));
		const { data, paths } = await parts(await loaded.save(edit(loaded.model, 'Ada', 'after')));
		expect(data).toBe(
			`${person(1, 'Ada')}<person id=""><name/><note/></person>${person(2, 'Bob')}`,
		);
		expect(paths).toEqual([PATH, ...[1, 2, 3].map((index) => `${PATH}[${index}]/ns0:name[1]`)]);
	});

	it('writes what is typed in a new item to its own node', async () => {
		const loaded = await load(section(blockItems));
		const added = edit(loaded.model, 'Ada', 'before');
		const run = paragraphWith(added, 'Click or tap').runs[0]!;
		run.text = 'Cyd';
		delete run.contentControl!.showingPlaceholder;
		const bytes = await loaded.save(added);
		expect((await parts(bytes)).data).toBe(
			`<person id=""><name>Cyd</name><note/></person>${person(1, 'Ada')}${person(2, 'Bob')}`,
		);
		// The saved document edits on from there.
		const again = await loadDocx(bytes);
		const { data } = await parts(await again.save(edit(again.model, 'Ada', 'delete')));
		expect(data).toBe(`<person id=""><name>Cyd</name><note/></person>${person(2, 'Bob')}`);
	});

	it('removes the node of a deleted item, in a table section too', async () => {
		const cell = (inner: string) => `<w:tc><w:p>${inner}</w:p></w:tc>`;
		const rows = names
			.map((name, i) =>
				item(
					10 + i,
					`<w:tr>${sdt(20 + i, `${bind('w', `${PATH}[${i + 1}]/ns0:name[1]`)}<w:text/>`, cell(r(name)))}${cell(r('x'))}</w:tr>`,
				),
			)
			.join('');
		const body = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${section(rows)}</w:tbl>`;
		const loaded = await load(body);
		const { data, paths } = await parts(await loaded.save(edit(loaded.model, 'Ada', 'delete')));
		expect(data).toBe(person(2, 'Bob'));
		expect(paths).toEqual([PATH, `${PATH}[1]/ns0:name[1]`]);
		const added = edit(loaded.model, 'Bob', 'after');
		expect((await parts(await loaded.save(added))).data).toBe(
			`${person(1, 'Ada')}${person(2, 'Bob')}<person id=""><name/><note/></person>`,
		);
	});

	it('removes the node of an item deleted as text', async () => {
		const loaded = await load(section(blockItems));
		const model = { ...loaded.model, blocks: loaded.model.blocks.slice(1) };
		expect((await parts(await loaded.save(model))).data).toBe(person(2, 'Bob'));
	});

	it('leaves the data alone when the items did not change', async () => {
		const loaded = await load(section(blockItems));
		paragraphWith(loaded.model, 'After').runs[0]!.text = 'Changed';
		const { data, paths } = await parts(await loaded.save(loaded.model));
		expect(data).toBe(names.map((name, i) => person(i + 1, name)).join(''));
		expect(paths).toHaveLength(3);
	});

	it('refuses an edit it could not save, and a save the data cannot follow', async () => {
		const refused = async (body: string) => {
			const { model } = await load(body);
			return editSectionItem(model, model.blocks, paragraphWith(model, 'Ada').id, 'after', {
				body: true,
			});
		};
		expect(await refused(section(blockItems, '//ns0:person'))).toBe('data');
		expect(await refused(section(blockItems) + p(nameControl(30, 1, 'Ada')))).toBe('data');
		const loaded = await load(section(blockItems), person(1, 'Ada'));
		await expect(loaded.save(edit(loaded.model, 'Ada', 'after'))).rejects.toThrow(
			'2 items for 1 nodes',
		);
	});
});
