import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { NS } from '../xml/index';
import { projectMerge } from './mail-merge/index';
import type { DocumentModel, Paragraph } from './model';
import { loadDocx } from './parse';
import { hasUnmatchedTextBoxFallback } from './patch-text-box-blocks';
import { relationshipResolver } from './relationship-allocator';
import { parseXml } from './xml';

// Word gives the VML copy of a text box hyperlink its own relationship to the same target (#1127).
const W = NS.w;
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const HYPERLINK = `${R}/hyperlink`;
const NAMESPACES = `xmlns:w="${W}" xmlns:r="${R}" xmlns:w14="${W14}" xmlns:mc="${MC}" xmlns:wps="${WPS}" xmlns:v="urn:schemas-microsoft-com:vml"`;
const FIELD = `<w:fldSimple w:instr=" MERGEFIELD Name \\* MERGEFORMAT "><w:r><w:t>«Name»</w:t></w:r></w:fldSimple>`;

const story = (rel: string, field: boolean) =>
	`<w:p><w:r><w:t xml:space="preserve">Header box </w:t></w:r>${field ? FIELD : ''}</w:p><w:p><w:hyperlink r:id="${rel}" w:history="1"><w:r><w:t>example.com</w:t></w:r></w:hyperlink></w:p>`;

const textBox = (choice: string, fallback: string) =>
	`<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" behindDoc="0"><wp:extent cx="2286000" cy="457200"/><wp:docPr id="1" name="Text Box 1"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent>${choice}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape id="Text Box 1" type="#_x0000_t202" style="position:absolute;width:180pt;height:36pt"><v:textbox><w:txbxContent>${fallback}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>`;

const rels = (entries: string) =>
	`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries}</Relationships>`;
const link = (id: string, target = 'https://example.com/') =>
	`<Relationship Id="${id}" Type="${HYPERLINK}" Target="${target}" TargetMode="External"/>`;

/** A document whose default header holds one text box; the fallback's link uses `fallbackRel`. */
async function build(fallbackRel: string, field = true, fallbackTarget?: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document ${NAMESPACES}><w:body><w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		rels(`<Relationship Id="rId1" Type="${R}/header" Target="header1.xml"/>`),
	);
	zip.file(
		'word/header1.xml',
		`<w:hdr ${NAMESPACES}><w:p>${textBox(story('rId2', field), story(fallbackRel, field))}</w:p></w:hdr>`,
	);
	const declared = [link('rId2')];
	if (fallbackRel !== 'rId2') declared.push(link(fallbackRel, fallbackTarget));
	zip.file('word/_rels/header1.xml.rels', rels(declared.join('')));
	return zip.generateAsync({ type: 'uint8array' });
}

const merge = (model: DocumentModel) =>
	projectMerge(
		model,
		{ records: [{ Name: 'Ada' }], fields: ['Name'] },
		0,
		1,
		{ locale: 'en-US' },
		{ keepFields: true, missing: 'keep' },
	).model;

/** `model` with the header text box's first run reading `text`. */
function editHeaderBox(model: DocumentModel, text: string): DocumentModel {
	const section = model.sections![0]!;
	const header = section.headers!.default!;
	const blocks = header.blocks.map((block) => {
		const paragraph = block as Paragraph;
		return {
			...paragraph,
			runs: paragraph.runs.map((run) => {
				const content = run.image?.textBoxContent;
				if (!content) return run;
				const [first, ...rest] = content.blocks as Paragraph[];
				const runs = first!.runs.map((item, i) => (i === 0 ? { ...item, text } : item));
				return {
					...run,
					image: {
						...run.image!,
						textBoxContent: { ...content, blocks: [{ ...first!, runs }, ...rest] },
					},
				};
			}),
		};
	});
	const headers = { ...section.headers, default: { ...header, blocks } };
	return { ...model, sections: [{ ...section, headers }, ...model.sections!.slice(1)] };
}

async function header(bytes: Uint8Array): Promise<string> {
	return (await JSZip.loadAsync(bytes)).file('word/header1.xml')!.async('string');
}

const fallbackOf = (xml: string) => xml.slice(xml.indexOf('<mc:Fallback>'));

describe('text box fallback whose hyperlink has its own relationship id', () => {
	it('carries a merged field result into the fallback and keeps its relationship id', async () => {
		const loaded = await loadDocx(await build('rId3'));
		const xml = await header(await loaded.save(merge(loaded.model)));
		const fallback = fallbackOf(xml);
		expect(xml.slice(0, xml.indexOf('<mc:Fallback>'))).toContain('Ada');
		expect(fallback).toContain('Ada');
		expect(fallback).not.toContain('«Name»');
		expect(fallback).toContain('r:id="rId3"');
	});

	it('carries a plain text edit into the fallback', async () => {
		const loaded = await loadDocx(await build('rId3', false));
		const xml = await header(await loaded.save(editHeaderBox(loaded.model, 'Header box edited')));
		expect(fallbackOf(xml)).toContain('Header box edited');
		expect(fallbackOf(xml)).toContain('r:id="rId3"');
	});

	it('still refuses when the fallback link points somewhere else', async () => {
		const loaded = await loadDocx(await build('rId3', true, 'https://example.org/'));
		await expect(loaded.save(merge(loaded.model))).rejects.toThrow(/legacy and modern versions/);
	});

	it('counts the two stories as one for Compare', () => {
		const doc = parseXml(
			`<w:hdr ${NAMESPACES}><w:p>${textBox(story('rId2', true), story('rId3', true))}</w:p></w:hdr>`,
		);
		const same = new Map([
			['rId2', { type: HYPERLINK, target: 'https://example.com/', mode: 'External' }],
			['rId3', { type: HYPERLINK, target: 'https://example.com/', mode: 'External' }],
		]);
		expect(hasUnmatchedTextBoxFallback(doc)).toBe(true);
		expect(hasUnmatchedTextBoxFallback(doc, relationshipResolver(same))).toBe(false);
		const other = new Map([
			...same,
			['rId3', { ...same.get('rId3')!, target: 'https://example.org/' }],
		]);
		expect(hasUnmatchedTextBoxFallback(doc, relationshipResolver(other))).toBe(true);
	});
});
