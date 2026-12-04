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

	it('refuses bytes that are not a message, such as a PDF or random binary', () => {
		const pdf = encode(
			'%PDF-1.7\n%\u00e2\u00e3\n1 0 obj\n<< /Type /Catalog >>\nendobj\ntrailer: x\n',
		);
		expect(() => parseEml(pdf)).toThrow(EmailFormatError);
		expect(() => parseEmail(pdf)).toThrow(EmailFormatError);
		let seed = 7;
		const noise = Uint8Array.from(
			{ length: 4096 },
			() => (seed = (seed * 1103515245 + 12345) >>> 0) >>> 24,
		);
		expect(() => parseEmail(noise)).toThrow(EmailFormatError);
		for (const text of [
			'<!DOCTYPE html>\n<html><body>x</body></html>',
			'<html>\n<p style="color: red">x</p>',
			'name,email\nAnn,ann@example.test\n',
			'Note: a\nthis is prose\nmore prose\n\nbody',
			`Subject: ${'\u0001\u0002\u0003\u0000'.repeat(4)}\n\nbody`,
		])
			expect(() => parseEml(encode(text)), text).toThrow(EmailFormatError);
	});

	it('reads a message whose header holds a stray control character, and drops it', () => {
		const subject = parseEml(
			encode('From: a@example.test\nSubject: before \u0013 after\nDate: x\n\nplain body'),
		);
		expect(subject.subject).toBe('before  after');
		expect(subject.body.text).toBe('plain body');
		const type = parseEml(
			encode('Subject: s\nContent-Type: text/plain; charset=utf-8\u0001\u0002\n\nbody'),
		);
		expect(type.headers.find((field) => field.name === 'Content-Type')?.value).toBe(
			'text/plain; charset=utf-8',
		);
		expect(type.body.text).toBe('body');
		const empty = parseEml(
			encode('From: Ann <ann@example.test>\nTo: Someone <\u0000>\nSubject: s\n\nbody'),
		);
		expect(empty.from).toEqual({ name: 'Ann', address: 'ann@example.test' });
		expect(empty.subject).toBe('s');
		expect(empty.body.text).toBe('body');
		expect(empty.to).toEqual([{ name: 'Someone' }]);
		for (const field of empty.headers) expect(field.value).not.toMatch(/[\u0000-\u0008]/);
	});

	it('reads any well-formed header block, indented or with fields mail rarely lists', () => {
		expect(parseEml(encode('  Subject: indented\nTo: a@example.test\n\nbody')).subject).toBe(
			'indented',
		);
		const status = parseEml(encode('Status: RO\nEnvelope-to: x\n\nbody'));
		expect(status.headers.map((field) => field.name)).toEqual(['Status', 'Envelope-to']);
		expect(status.body.text).toBe('body');
		const attached = parseEml(
			encode(`Subject: outer
Content-Type: multipart/mixed; boundary="m"

--m
Content-Type: message/rfc822

Status: RO
Envelope-to: x

inner body
--m--
`),
		);
		expect(attached.attachments[0]?.message?.body.text).toContain('inner body');
	});

	it('reads a message after a byte order mark or an mbox separator line', () => {
		const bom = Uint8Array.from([0xef, 0xbb, 0xbf, ...encode('Subject: Hi\n\nbody')]);
		expect(parseEml(bom).subject).toBe('Hi');
		expect(
			parseEml(encode('From a@example.test Mon Jan  1 12:00:00 2024\nSubject: Hi\n\nb')).subject,
		).toBe('Hi');
		const field = parseEml(encode('From : ann@example.test\nSubject: Hi\n\nb'));
		expect(field.from).toEqual({ address: 'ann@example.test' });
	});

	it('keeps every author of a From field', () => {
		const result = parseEml(
			encode('From: Ann <ann@example.test>, bob@example.test\nSubject: s\n\nb'),
		);
		expect(result.from).toEqual({ name: 'Ann', address: 'ann@example.test' });
		expect(result.authors).toEqual([result.from, { address: 'bob@example.test' }]);
		expect(parseEml(encode('From: ann@example.test\n\nb')).authors).toBeUndefined();
	});

	it('prints every text/html part of a mixed message, an alternative still replacing', () => {
		const result = parseEml(
			encode(`Subject: two
Content-Type: multipart/mixed; boundary="m"

--m
Content-Type: multipart/alternative; boundary="a"

--a
Content-Type: text/html

<p>plain-alt</p>
--a
Content-Type: text/html

<p>first</p>
--a--
--m
Content-Type: text/html

<p>second</p>
--m--
`),
		);
		expect(result.body.html).toContain('first');
		expect(result.body.html).toContain('second');
		expect(result.body.html).not.toContain('plain-alt');
		expect(result.attachments).toEqual([]);
	});

	it('keeps plain-text parts beside an HTML alternative, in order', () => {
		const result = parseEml(
			encode(`Subject: three
Content-Type: multipart/mixed; boundary="m"

--m
Content-Type: text/plain

intro <one> & two
--m
Content-Type: multipart/alternative; boundary="a"

--a
Content-Type: text/plain

alt text
--a
Content-Type: multipart/related; boundary="r"

--r
Content-Type: text/html

<p>alt html</p>
--r--
--a--
--m
Content-Type: text/plain

footer
--m--
`),
		);
		const html = result.body.html ?? '';
		expect(html).toContain('intro &lt;one&gt; &amp; two');
		expect(html.indexOf('intro')).toBeLessThan(html.indexOf('alt html'));
		expect(html.indexOf('alt html')).toBeLessThan(html.indexOf('footer'));
		expect(html).not.toContain('alt text');
		expect(result.body.text).toBe('intro <one> & two\n\nalt text\n\nfooter');
	});
});
