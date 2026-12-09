import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { createDocument } from '../docx/model';
import { saveDocx } from '../docx/save';
import { WORD_NS } from '../docx/xml';
import { setDocxRunText } from './docx';
import { acceptDocxRevisions, setDocxTrackChanges } from './docx-revisions';
import { findAutomationTool, inspectDocx } from './index';

/** A document whose body is `body`, recording changes. */
async function docx(body: string) {
	const zip = await JSZip.loadAsync(await saveDocx(createDocument()));
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${WORD_NS}"><w:trackRevisions/></w:settings>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const part = async (bytes: Uint8Array, name: string) =>
	(await (await JSZip.loadAsync(bytes)).file(name)?.async('string')) ?? '';
const by = (author: string, id: number) =>
	`w:id="${id}" w:author="${author}" w:date="2026-01-01T00:00:00Z"`;
const texts = async (bytes: Uint8Array) =>
	(await inspectDocx(bytes)).blocks.map((block) =>
		block.type === 'paragraph' ? block.runs.map((run) => run.text).join('') : 'table',
	);

const BODY =
	`<w:p><w:r><w:t xml:space="preserve">Dear </w:t></w:r><w:ins ${by('Ann', 1)}><w:r><w:t>FirstName</w:t></w:r></w:ins><w:del ${by('Ben', 2)}><w:r><w:delText>Name</w:delText></w:r></w:del></w:p>` +
	`<w:p><w:r><w:rPr><w:b/><w:rPrChange ${by('Ann', 3)}><w:rPr/></w:rPrChange></w:rPr><w:t>City</w:t></w:r><w:ins ${by('Ben', 4)}><w:r><w:t xml:space="preserve"> Status</w:t></w:r></w:ins></w:p>`;

describe('accepting tracked changes', () => {
	it('accepts every change, and leaves Track Changes on', async () => {
		const { bytes, accepted, remaining, warnings } = await acceptDocxRevisions(await docx(BODY));
		expect({ accepted, remaining }).toEqual({ accepted: 4, remaining: 0 });
		expect(warnings.join()).not.toContain('could not be accepted');
		expect(await texts(bytes)).toEqual(['Dear FirstName', 'City Status']);
		const xml = await part(bytes, 'word/document.xml');
		expect(xml).not.toMatch(/w:ins |w:del |rPrChange|delText/u);
		expect(xml).toContain('<w:b/>');
		expect(await part(bytes, 'word/settings.xml')).toContain('<w:trackRevisions/>');
	});

	it("accepts only one reviewer's changes", async () => {
		const { bytes, accepted, remaining } = await acceptDocxRevisions(await docx(BODY), {
			author: 'Ben',
		});
		expect({ accepted, remaining }).toEqual({ accepted: 2, remaining: 2 });
		const xml = await part(bytes, 'word/document.xml');
		expect(xml).not.toContain('w:author="Ben"');
		expect(xml.match(/w:author="Ann"/gu)).toHaveLength(2);
		expect(await texts(bytes)).toEqual(['Dear FirstName', 'City Status']);
		const none = await acceptDocxRevisions(bytes, { author: 'Nobody' });
		expect({ accepted: none.accepted, remaining: none.remaining }).toEqual({
			accepted: 0,
			remaining: 2,
		});
	});

	it('keeps a change it cannot accept tracked, accepting the others', async () => {
		const input = await docx(
			`${BODY}<w:p><w:pPr><w:rPr><w:del ${by('Ann', 5)}/></w:rPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>`,
		);
		const { bytes, accepted, remaining, warnings } = await acceptDocxRevisions(input);
		expect({ accepted, remaining }).toEqual({ accepted: 4, remaining: 1 });
		expect(warnings).toContain('1 tracked change(s) could not be accepted and are still tracked.');
		expect(await texts(bytes)).toEqual(['Dear FirstName', 'City Status', 'Item']);
	});
});

describe('turning Track Changes on and off', () => {
	it('lets the direct edit tools write once it is off', async () => {
		const input = await docx('<w:p><w:r><w:t>City</w:t></w:r></w:p>');
		await expect(setDocxRunText(input, 'p0', 0, 'Item')).rejects.toThrow('Only ordinary text runs');
		const off = await setDocxTrackChanges(input, false);
		expect(off.changed).toBe(true);
		expect(await part(off.bytes, 'word/settings.xml')).not.toContain('trackRevisions');
		const edited = await setDocxRunText(off.bytes, 'p0', 0, 'Item');
		expect(await texts(edited.bytes)).toEqual(['Item']);
		const on = await setDocxTrackChanges(edited.bytes, true);
		expect(on.changed).toBe(true);
		expect(await part(on.bytes, 'word/settings.xml')).toContain('<w:trackRevisions/>');
		expect((await setDocxTrackChanges(on.bytes, true)).changed).toBe(false);
	});
});

it('accepts and turns Track Changes off through the tool definitions', async () => {
	const accept = findAutomationTool('docx_accept_revisions');
	const track = findAutomationTool('docx_set_track_changes');
	if (accept?.kind !== 'edit' || track?.kind !== 'edit') throw new Error('expected edit tools');
	const accepted = await accept.run(await docx(BODY), { author: 'Ann' });
	expect(accepted).toMatchObject({ accepted: 2, remaining: 2 });
	const off = await track.run(accepted.bytes!, { enabled: false });
	expect(await part(off.bytes!, 'word/settings.xml')).not.toContain('trackRevisions');
	await expect(track.run(off.bytes!, {})).rejects.toThrow(
		'Invalid docx_set_track_changes parameters',
	);
	await expect(accept.run(off.bytes!, { author: '' })).rejects.toThrow(
		'Invalid docx_accept_revisions parameters',
	);
});
