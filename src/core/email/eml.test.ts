import { describe, expect, it } from 'vitest';
import { parseEml } from './eml';
import { EmailFormatError } from './limits';
import { parseEmail } from './detect';

const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC',
	),
	(char) => char.charCodeAt(0),
);
const base64 = (bytes: Uint8Array) => btoa(String.fromCharCode(...bytes));
const encode = (text: string) => new TextEncoder().encode(text.replace(/\n/g, '\r\n'));

export const SAMPLE_EML = `From: =?UTF-8?B?SsO8cmdlbiBNw7xsbGVy?= <jurgen@example.test>
To: "Doe, Jane" <jane@example.test>, bob@example.test (Bob)
Cc: team: carol@example.test, Dan <dan@example.test>;
Subject: =?ISO-8859-1?Q?Caf=E9?= =?ISO-8859-1?Q?_menu?=
 for Friday
Date: Tue, 1 Jul 2003 10:52:37 +0200 (CEST)
MIME-Version: 1.0
Content-Type: multipart/mixed; boundary="outer"

This is a multi-part message in MIME format.
--outer
Content-Type: multipart/alternative; boundary="alt"

--alt
Content-Type: text/plain; charset=utf-8
Content-Transfer-Encoding: quoted-printable

Caf=C3=A9 is open. This line is soft=
ly broken.
--alt
Content-Type: multipart/related; boundary="rel"

--rel
Content-Type: text/html; charset=utf-8
Content-Transfer-Encoding: quoted-printable

<html><body><p>Caf=C3=A9 <b>open</b></p><img src=3D"cid:logo@x" alt=3D"Logo"></body></html>
--rel
Content-Type: image/png
Content-Transfer-Encoding: base64
Content-ID: <logo@x>

${base64(PNG)}
--rel--
--alt--
--outer
Content-Type: application/pdf; name="=?UTF-8?Q?r=C3=A9sum=C3=A9.pdf?="
Content-Disposition: attachment; filename*=UTF-8''r%C3%A9sum%C3%A9.pdf
Content-Transfer-Encoding: base64

JVBERi0xLjQK
--outer
Content-Type: message/rfc822

From: inner@example.test
Subject: Forwarded
Content-Type: text/plain

Inner body
--outer--
`;

describe('parseEml', () => {
	const message = parseEml(encode(SAMPLE_EML));

	it('reads the header fields with encoded words, groups and comments', () => {
		expect(message.from).toEqual({ name: 'Jürgen Müller', address: 'jurgen@example.test' });
		expect(message.to).toEqual([
			{ name: 'Doe, Jane', address: 'jane@example.test' },
			{ name: 'Bob', address: 'bob@example.test' },
		]);
		expect(message.cc).toEqual([
			{ address: 'carol@example.test' },
			{ name: 'Dan', address: 'dan@example.test' },
		]);
		expect(message.subject).toBe('Café menu for Friday');
		expect(message.date?.toISOString()).toBe('2003-07-01T08:52:37.000Z');
		expect(message.headers.find((h) => h.name === 'MIME-Version')?.value).toBe('1.0');
	});

	it('keeps both bodies of an alternative, decoding quoted-printable and charsets', () => {
		expect(message.body.text).toBe('Café is open. This line is softly broken.');
		expect(message.body.html).toContain('Café <b>open</b>');
		expect(message.body.htmlSource).toBe('html');
	});

	it('returns inline pictures and attachments with their decoded bytes', () => {
		const [logo, pdf, inner] = message.attachments;
		expect(logo).toMatchObject({ contentId: 'logo@x', mimeType: 'image/png', inline: true });
		expect(logo!.bytes).toEqual(PNG);
		expect(pdf).toMatchObject({ name: 'résumé.pdf', inline: false });
		expect(new TextDecoder().decode(pdf!.bytes)).toBe('%PDF-1.4\n');
		expect(inner!.mimeType).toBe('message/rfc822');
		expect(inner!.message?.subject).toBe('Forwarded');
		expect(inner!.message?.body.text).toBe('Inner body');
		expect(inner!.name).toBe('Forwarded.eml');
	});

	it('reads a bare single-part message and format=flowed text', () => {
		const flowed = parseEml(
			encode(
				'Subject: hi\nContent-Type: text/plain; charset=us-ascii; format=flowed\n\nOne \ntwo\n',
			),
		);
		expect(flowed.body.text).toBe('One two\n');
		expect(flowed.to).toEqual([]);
	});

	it('decodes a legacy charset with the platform decoder', () => {
		const bytes = Uint8Array.from([
			...encode('Subject: x\nContent-Type: text/plain; charset=windows-1251\n\n'),
			0xcf,
			0xf0,
			0xe8,
		]);
		expect(parseEml(bytes).body.text).toBe('При');
	});

	it('warns about an unknown charset and falls back', () => {
		const result = parseEml(
			encode('Subject: x\nContent-Type: text/plain; charset=x-nope\n\nhello'),
		);
		expect(result.body.text).toBe('hello');
		expect(result.warnings[0]).toMatch(/x-nope/);
	});

	it('refuses a compound file and input without header fields', () => {
		expect(() => parseEml(Uint8Array.from([0xd0, 0xcf, 0x11, 0xe0, 0, 0]))).toThrow(
			EmailFormatError,
		);
		expect(() => parseEml(encode('just text, no headers'))).toThrow(EmailFormatError);
	});

	it('chooses the reader by the first bytes', () => {
		expect(parseEmail(encode(SAMPLE_EML)).format).toBe('eml');
	});
});
