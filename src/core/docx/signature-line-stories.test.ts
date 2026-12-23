import { describe, expect, it } from 'vitest';

import { documentSignatureLines, loadDocx, signatureLineImage } from './index';
import { createDocument, type Block } from './model';
import { saveDocx } from './save';
import { signatureLinePlaceholderPng, type SignatureLineSpec } from './signature-line';
import { must } from './test-support/access';

const MEDIA = { partName: 'word/media/line.png', contentType: 'image/png' };
const line = (digit: string, signer: string): SignatureLineSpec => ({
	id: `{${digit.repeat(8)}-0000-0000-0000-000000000000}`,
	suggestedSigner: signer,
	allowComments: true,
	showSignDate: true,
});
const HEADER = line('1', 'Header Signer');
const FOOTER = line('2', 'Footer Signer');
const BODY = line('3', 'Body Signer');

const story = (id: string, spec: SignatureLineSpec): Block[] => [
	{ type: 'paragraph', id, runs: [{ text: '', image: signatureLineImage(spec, MEDIA) }] },
];

/** A document opened from a file, with one signature line in its body, its header and its footer. */
async function documentWithLines() {
	const loaded = await loadDocx(await saveDocx(createDocument()));
	const model = structuredClone(loaded.model);
	const section = must(model.sections?.[0], 'section');
	model.blocks = story('b1', BODY);
	section.headers = { default: { partName: 'word/header1.xml', blocks: story('h1', HEADER) } };
	section.footers = { default: { partName: 'word/footer1.xml', blocks: story('f1', FOOTER) } };
	return { loaded, model, section };
}

describe('documentSignatureLines', () => {
	it('lists the lines of the body, then of the headers and footers', async () => {
		const { model } = await documentWithLines();
		expect(documentSignatureLines(model)).toEqual([BODY, HEADER, FOOTER]);
		expect(documentSignatureLines({ ...model, sections: [] })).toEqual([BODY]);
	});

	it('lists a line that several headers repeat once', async () => {
		const { model, section } = await documentWithLines();
		const first = { partName: 'word/header2.xml', blocks: story('h2', HEADER) };
		section.headers = { ...section.headers, first };
		model.sections = [section, { ...section, headers: { default: first } }];
		expect(documentSignatureLines(model)).toEqual([BODY, HEADER, FOOTER]);
	});

	it('finds them in a file that was saved and opened again', async () => {
		const { loaded, model } = await documentWithLines();
		const media = new Map([
			[MEDIA.partName, { bytes: signatureLinePlaceholderPng(), contentType: MEDIA.contentType }],
		]);
		const { model: reopened } = await loadDocx(await loaded.save(model, media));
		expect(documentSignatureLines(reopened)).toEqual([BODY, HEADER, FOOTER]);
	});
});
