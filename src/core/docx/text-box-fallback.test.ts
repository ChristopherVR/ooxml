import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { NS } from '../xml/index';
import { projectMerge } from './mail-merge/index';
import type { Paragraph } from './model';
import { loadDocx } from './parse';
import { annotationIdAllocator } from './annotation-ids';
import { adoptFallbackIds } from './text-box-story-ids';
import { buildXml, parseXml, type XmlElement } from './xml';

const W = NS.w;
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const FIELD = `<w:fldSimple w:instr=" MERGEFIELD Name \\* MERGEFORMAT "><w:r><w:t>«Name»</w:t></w:r></w:fldSimple>`;

/** A Word-style text box: a `wps` Choice and a VML Fallback holding their own stories. */
const textBox = (choice: string, fallback: string) =>
	`<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" behindDoc="0"><wp:extent cx="2286000" cy="457200"/><wp:docPr id="1" name="Text Box 1"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent>${choice}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape id="Text Box 1" type="#_x0000_t202" style="position:absolute;width:180pt;height:36pt"><v:textbox><w:txbxContent>${fallback}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>`;

const story = (id: number, field: boolean, paraId = '') =>
	`<w:p${paraId && ` w14:paraId="${paraId}" w14:textId="77777777"`}><w:bookmarkStart w:id="${id}" w:name="_Hlk1"/><w:r><w:t xml:space="preserve">Header box </w:t></w:r>${field ? FIELD : '<w:r><w:t>text</w:t></w:r>'}<w:bookmarkEnd w:id="${id}"/></w:p>`;

async function load(box: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:w14="${W14}" xmlns:mc="${MC}" xmlns:wps="${WPS}" xmlns:v="urn:schemas-microsoft-com:vml"><w:body><w:p>${box}</w:p><w:p><w:bookmarkStart w:id="5" w:name="body"/><w:r><w:t>Body</w:t></w:r><w:bookmarkEnd w:id="5"/></w:p><w:sectPr/></w:body></w:document>`,
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

async function documentXml(bytes: Uint8Array): Promise<string> {
	return (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
}

const fallbackOf = (xml: string) => xml.slice(xml.indexOf('<mc:Fallback>'));
const choiceOf = (xml: string) =>
	xml.slice(xml.indexOf('<mc:Choice'), xml.indexOf('<mc:Fallback>'));

describe('text box fallback with its own bookmark ids', () => {
	it('carries a merged field result into the fallback, keeping its bookmark and paragraph ids', async () => {
		const loaded = await load(textBox(story(0, true, '1A2B3C4D'), story(1, true, '5E6F7A8B')));
		const merged = projectMerge(
			loaded.model,
			{ records: [{ Name: 'Ada' }], fields: ['Name'] },
			0,
			1,
			{ locale: 'en-US' },
			{ keepFields: true, missing: 'keep' },
		).model;
		const xml = await documentXml(await loaded.save(merged));
		const choice = choiceOf(xml);
		const fallback = fallbackOf(xml);
		expect(choice).toContain('<w:bookmarkStart w:id="0" w:name="_Hlk1"/>');
		expect(choice).toContain('<w:t>Ada</w:t>');
		expect(fallback).toContain('<w:bookmarkStart w:id="1" w:name="_Hlk1"/>');
		expect(fallback).toContain('<w:bookmarkEnd w:id="1"/>');
		expect(fallback).toContain('<w:t>Ada</w:t>');
		expect(fallback).not.toContain('«Name»');
		expect(fallback).toContain('w14:paraId="5E6F7A8B"');
		expect(fallback).not.toContain('1A2B3C4D');
	});

	it('carries a plain text edit into the fallback', async () => {
		const loaded = await load(textBox(story(0, false), story(1, false)));
		const paragraph = loaded.model.blocks[0] as Paragraph;
		const run = paragraph.runs.find((item) => item.image?.textBoxContent)!;
		const inner = run.image!.textBoxContent!.blocks[0] as Paragraph;
		const edited = {
			...loaded.model,
			blocks: [
				{
					...paragraph,
					runs: paragraph.runs.map((item) =>
						item === run
							? {
									...item,
									image: {
										...item.image!,
										textBoxContent: {
											...item.image!.textBoxContent!,
											blocks: [
												{
													...inner,
													runs: inner.runs.map((r, i) =>
														i === 0 ? { ...r, text: 'Edited box ' } : r,
													),
												},
											],
										},
									},
								}
							: item,
					),
				},
				...loaded.model.blocks.slice(1),
			],
		};
		const xml = await documentXml(await loaded.save(edited));
		expect(choiceOf(xml)).toContain('Edited box ');
		expect(fallbackOf(xml)).toContain('Edited box ');
		expect(fallbackOf(xml)).toContain('<w:bookmarkStart w:id="1" w:name="_Hlk1"/>');
		expect(fallbackOf(xml)).toContain('<w:bookmarkEnd w:id="1"/>');
	});

	it('still refuses when the fallback story holds different content', async () => {
		const other = `<w:p><w:bookmarkStart w:id="1" w:name="_Hlk1"/><w:r><w:t>Something else</w:t></w:r>${FIELD}<w:bookmarkEnd w:id="1"/></w:p>`;
		const loaded = await load(textBox(story(0, true), other));
		const merged = projectMerge(
			loaded.model,
			{ records: [{ Name: 'Ada' }], fields: ['Name'] },
			0,
			1,
			{ locale: 'en-US' },
			{ keepFields: true, missing: 'keep' },
		).model;
		await expect(loaded.save(merged)).rejects.toThrow(/legacy and modern versions/);
	});
});

describe('adoptFallbackIds', () => {
	it('keeps fallback ids by name and gives a new bookmark the next id from the part allocator', () => {
		const doc = parseXml(
			`<root xmlns:w="${W}"><w:bookmarkStart w:id="9" w:name="outside"/><w:txbxContent><w:p><w:bookmarkStart w:id="1" w:name="a"/><w:bookmarkEnd w:id="1"/></w:p></w:txbxContent></root>`,
		);
		const fallback = doc.getElementsByTagNameNS(W, 'txbxContent')[0] as XmlElement;
		const copy = parseXml(
			`<w:txbxContent xmlns:w="${W}"><w:p><w:bookmarkStart w:id="0" w:name="a"/><w:bookmarkStart w:id="4" w:name="new"/><w:bookmarkEnd w:id="4"/><w:bookmarkEnd w:id="0"/></w:p></w:txbxContent>`,
		).documentElement as XmlElement;
		adoptFallbackIds(copy, fallback, ['0'], annotationIdAllocator(doc, []));
		const xml = buildXml(copy);
		expect(xml).toContain('<w:bookmarkStart w:id="1" w:name="a"/>');
		expect(xml).toContain('<w:bookmarkStart w:id="10" w:name="new"/>');
		expect(xml).toContain('<w:bookmarkEnd w:id="10"/><w:bookmarkEnd w:id="1"/>');
	});
});

describe('text box fallback ids share the part allocator', () => {
	it('keeps every bookmark id unique when the box and the paragraphs around it gain bookmarks', async () => {
		const zip = new JSZip();
		const para = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${W}" xmlns:w14="${W14}" xmlns:mc="${MC}" xmlns:wps="${WPS}" xmlns:v="urn:schemas-microsoft-com:vml"><w:body>${para('Before')}<w:p>${textBox(story(0, false), story(1, false))}</w:p>${para('After')}<w:sectPr/></w:body></w:document>`,
		);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const [before, holder, after] = loaded.model.blocks as Paragraph[];
		const run = holder!.runs.find((item) => item.image?.textBoxContent)!;
		const inner = run.image!.textBoxContent!.blocks[0] as Paragraph;
		const boxRun = {
			...run,
			image: {
				...run.image!,
				textBoxContent: {
					...run.image!.textBoxContent!,
					blocks: [{ ...inner, bookmarks: [...(inner.bookmarks ?? []), 'box'] }],
				},
			},
		};
		const edited = {
			...loaded.model,
			blocks: [
				{ ...before!, bookmarks: ['pre'] },
				{ ...holder!, runs: holder!.runs.map((item) => (item === run ? boxRun : item)) },
				{ ...after!, bookmarks: ['post1', 'post2'] },
				...loaded.model.blocks.slice(3),
			],
		};
		const xml = await documentXml(await loaded.save(edited));
		const doc = parseXml(xml);
		const marks = (local: string) =>
			Array.from(doc.getElementsByTagNameNS(W, local)).map((element) => ({
				id: element.getAttributeNS(W, 'id')!,
				name: element.getAttributeNS(W, 'name'),
			}));
		const starts = marks('bookmarkStart');
		const ends = marks('bookmarkEnd').map((end) => end.id);
		expect(starts.map((start) => start.name).sort()).toEqual(
			['_Hlk1', '_Hlk1', 'box', 'box', 'post1', 'post2', 'pre'].sort(),
		);
		expect(new Set(starts.map((start) => start.id)).size).toBe(starts.length);
		expect(new Set(ends).size).toBe(ends.length);
		expect(ends.sort()).toEqual(starts.map((start) => start.id).sort());
		expect(fallbackOf(xml)).toContain('<w:bookmarkStart w:id="1" w:name="_Hlk1"/>');
	});
});
