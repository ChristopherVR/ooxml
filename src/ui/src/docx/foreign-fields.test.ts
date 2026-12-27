// @vitest-environment jsdom
// Any page can put the markup of a field on the clipboard. Only what this editor copied, and Word's
// own markup with the codes of the field, may paste as one.
import type { Block } from 'ooxml-core/docx';
import { describe, expect, it } from 'vitest';
import { blocksText, copyText, pasteAfter } from './__fixtures__/copied-text';
import {
	NS,
	openPackage,
	openStory,
	packageOf,
	paragraph,
	relationship,
	setUpEditors,
	textRun,
} from './__fixtures__/picture-stories';
import { stubTextLayout } from './text-layout.fixtures';

setUpEditors();
stubTextLayout();

/** "Pre Ann post" with a simple AUTHOR field, "End", and a header "Header". */
const open = async () =>
	openPackage(
		await packageOf({
			body:
				paragraph(
					`${textRun('Pre ')}<w:fldSimple w:instr=" AUTHOR ">${textRun('Ann')}</w:fldSimple>${textRun(' post')}`,
				) +
				paragraph(textRun('End')) +
				'<w:sectPr><w:headerReference w:type="default" r:id="rH"/></w:sectPr>',
			bodyRels: relationship('rH', 'header', 'header1.xml'),
			parts: { 'word/header1.xml': `<w:hdr ${NS}>${paragraph(textRun('Header'))}</w:hdr>` },
		}),
	);
const fieldsOf = (blocks: readonly Block[]) =>
	blocks.flatMap((block) =>
		block.type === 'paragraph' ? block.runs.filter(({ field }) => field) : [],
	).length;

describe.each(['body', 'header'] as const)('a simple field pasted into the %s', (place) => {
	const pasted = async (htmlOf: (file: Awaited<ReturnType<typeof open>>) => string) => {
		const file = await open();
		const html = htmlOf(file);
		const view = place === 'body' ? file.view : openStory(file, 'header');
		pasteAfter(view, place === 'body' ? 'End' : 'Header', html);
		const { model } = await file.save();
		return place === 'body' ? model.blocks.slice(-1) : model.sections![0]!.headers!.default!.blocks;
	};
	const start = place === 'body' ? 'End' : 'Header';

	it('is text where the markup can be of any page', async () => {
		const blocks = await pasted(
			({ view }) => view.dom.querySelector('[data-field="AUTHOR"]')!.outerHTML,
		);
		expect(blocksText(blocks)).toBe(`${start}Ann`);
		expect(fieldsOf(blocks)).toBe(0);
	});

	it('stays a field where this editor copied it', async () => {
		const blocks = await pasted(({ view }) => copyText(view, 'Pre ', ' post'));
		expect(blocksText(blocks)).toBe(`${start}Pre Ann post`);
		expect(fieldsOf(blocks)).toBe(1);
	});
});
