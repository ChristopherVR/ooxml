import { describe, expect, it } from 'vitest';
import { parseEmail } from './detect';
import { EmailFormatError } from './limits';
import { parseMsg } from './msg';
import { buildMsg, compressRtfLiterals, type MsgSpec } from './test-support/msg-builder';

const utf8 = (text: string) => new TextEncoder().encode(text);
const SENT = new Date('2024-03-05T14:30:00Z');

export const SAMPLE_MSG: MsgSpec = {
	props: [
		{ id: 0x0037, unicode: 'Quarterly report é' },
		{ id: 0x0042, unicode: 'Ann Sender' },
		{ id: 0x0064, unicode: 'EX' },
		{ id: 0x0065, unicode: '/O=EXCHANGE/OU=FIRST/CN=RECIPIENTS/CN=ANN' },
		{ id: 0x5d02, unicode: 'ann@example.test' },
		{ id: 0x0039, time: SENT },
		{ id: 0x1000, unicode: 'Plain body' },
		{ id: 0x3fde, int: 65001 },
	],
	recipients: [
		[
			{ id: 0x0c15, int: 1 },
			{ id: 0x3001, unicode: 'Bob' },
			{ id: 0x39fe, unicode: 'bob@example.test' },
		],
		[
			{ id: 0x0c15, int: 2 },
			{ id: 0x3001, unicode: 'Carol' },
			{ id: 0x3003, unicode: 'carol@example.test' },
		],
		[
			{ id: 0x0c15, int: 3 },
			{ id: 0x3001, unicode: 'Hidden' },
		],
	],
	attachments: [
		{
			props: [
				{ id: 0x3705, int: 1 },
				{ id: 0x3707, unicode: 'numbers.csv' },
				{ id: 0x3701, binary: utf8('a,b\n1,2\n') },
			],
		},
		{
			props: [
				{ id: 0x3705, int: 1 },
				{ id: 0x3707, unicode: 'logo.png' },
				{ id: 0x370e, unicode: 'image/png' },
				{ id: 0x3712, unicode: 'logo@x' },
				{ id: 0x3701, binary: Uint8Array.from([0x89, 0x50, 0x4e, 0x47]) },
			],
		},
		{
			props: [
				{ id: 0x3705, int: 5 },
				{ id: 0x3001, unicode: 'Earlier note' },
			],
			embedded: {
				props: [
					{ id: 0x0037, string8: Uint8Array.from([0x4e, 0x6f, 0x74, 0x65, 0xe9]) },
					{ id: 0x3ffd, int: 1252 },
					{ id: 0x1000, unicode: 'Embedded body' },
				],
			},
		},
	],
};

describe('parseMsg', () => {
	it('reads headers, recipients by type, the sent time and attachments', () => {
		const message = parseMsg(buildMsg(SAMPLE_MSG));
		expect(message.format).toBe('msg');
		expect(message.subject).toBe('Quarterly report é');
		expect(message.from).toEqual({ name: 'Ann Sender', address: 'ann@example.test' });
		expect(message.to).toEqual([{ name: 'Bob', address: 'bob@example.test' }]);
		expect(message.cc).toEqual([{ name: 'Carol', address: 'carol@example.test' }]);
		expect(message.bcc).toEqual([{ name: 'Hidden' }]);
		expect(message.date?.toISOString()).toBe(SENT.toISOString());
		expect(message.body).toEqual({ text: 'Plain body', textSource: 'text' });
		const [csv, logo, note] = message.attachments;
		expect(csv).toMatchObject({ name: 'numbers.csv', inline: false });
		expect(new TextDecoder().decode(csv!.bytes)).toBe('a,b\n1,2\n');
		expect(logo).toMatchObject({ mimeType: 'image/png', contentId: 'logo@x', inline: false });
		expect(note).toMatchObject({
			name: 'Earlier note.msg',
			mimeType: 'application/vnd.ms-outlook',
		});
		expect(note!.message?.subject).toBe(`Note${String.fromCharCode(0xe9)}`);
		expect(note!.message?.body.text).toBe('Embedded body');
	});

	it('takes the HTML body from compressed RTF and marks cid pictures inline', () => {
		const rtf = String.raw`{\rtf1\ansi\fromhtml1 {\*\htmltag <p>}Hi {\*\htmltag <img src="cid:logo@x">}{\*\htmltag </p>}}`;
		const spec: MsgSpec = {
			...SAMPLE_MSG,
			props: [
				...SAMPLE_MSG.props.filter((prop) => prop.id !== 0x1000),
				{ id: 0x1009, binary: compressRtfLiterals(rtf) },
			],
		};
		const message = parseMsg(buildMsg(spec));
		expect(message.body.html).toBe('<p>Hi <img src="cid:logo@x"></p>');
		expect(message.body.htmlSource).toBe('rtf');
		expect(message.attachments[1]!.inline).toBe(true);
	});

	it('prefers PidTagHtml and decodes it in the internet code page', () => {
		const spec: MsgSpec = {
			props: [...SAMPLE_MSG.props, { id: 0x1013, binary: utf8('<p>été</p>') }],
		};
		expect(parseMsg(buildMsg(spec)).body.html).toBe('<p>été</p>');
	});

	it('falls back to plain text from RTF and to display lists without recipient storages', () => {
		const rtf = String.raw`{\rtf1\ansi Line one\par Line two}`;
		const spec: MsgSpec = {
			props: [
				{ id: 0x0037, unicode: 'x' },
				{ id: 0x0e04, unicode: 'Bob; Carol' },
				{ id: 0x1009, binary: compressRtfLiterals(rtf) },
			],
		};
		const message = parseMsg(buildMsg(spec));
		expect(message.body).toMatchObject({ text: 'Line one\nLine two', textSource: 'rtf' });
		expect(message.body.htmlSource).toBe('rtf');
		expect(message.body.html).toContain('<p style="margin:0 0 0">Line one</p>');
		expect(message.to).toEqual([{ name: 'Bob' }, { name: 'Carol' }]);
	});

	it('records a corrupt RTF body as a warning', () => {
		const spec: MsgSpec = {
			props: [
				{ id: 0x0037, unicode: 'x' },
				{ id: 0x1009, binary: Uint8Array.from([1, 2, 3]) },
			],
		};
		expect(parseMsg(buildMsg(spec)).warnings[0]).toMatch(/RTF body/);
	});

	it('refuses files that are not Outlook messages', () => {
		expect(() => parseMsg(utf8('Subject: x\r\n\r\n'))).toThrow(EmailFormatError);
		expect(() => parseMsg(buildMsg({ props: [] }).fill(0, 512))).toThrow(EmailFormatError);
	});

	it('chooses the reader by the first bytes', () => {
		expect(parseEmail(buildMsg(SAMPLE_MSG)).format).toBe('msg');
	});
});
