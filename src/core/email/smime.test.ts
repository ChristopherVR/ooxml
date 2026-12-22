import { describe, expect, it } from 'vitest';
import { encodeBase64 } from '../digest/base64';
import { exportEmailHtml } from './html-export';
import { parseEml } from './eml';
import { EmailLimitError } from './limits';
import { parseMsg } from './msg';
import { readSmime } from './smime';
import { buildMsg, fromHex } from './test-support/msg-builder';
import { printHtml } from './test-support/pdf-print';

const utf8 = (text: string) => new TextEncoder().encode(text);
const join = (...parts: (Uint8Array | number[])[]) =>
	Uint8Array.from(parts.flatMap((part) => [...part]));

/** A value with a definite length. */
function der(tag: number, ...content: (Uint8Array | number[])[]): Uint8Array {
	const body = join(...content);
	const length =
		body.length < 128
			? [body.length]
			: [0x83, body.length >> 16, (body.length >> 8) & 0xff, body.length & 0xff];
	return join([tag], length, body);
}
/** A value with an indefinite length, as a sender that streams writes it. */
const ber = (tag: number, ...content: (Uint8Array | number[])[]) =>
	join([tag, 0x80], ...content, [0, 0]);

const oid = (hex: string) => der(0x06, fromHex(hex));
const DATA = oid('2a864886f70d010701');
const SIGNED = oid('2a864886f70d010702');
const ENVELOPED = oid('2a864886f70d010703');
const COMPRESSED = oid('2a864886f70d0109100109');

export const signedData = (content: Uint8Array, make = der, split = 0) => {
	const octets = split
		? make(
				0x24,
				...Array.from({ length: Math.ceil(content.length / split) }, (_, index) =>
					der(0x04, content.subarray(index * split, (index + 1) * split)),
				),
			)
		: der(0x04, content);
	return make(
		0x30,
		SIGNED,
		make(0xa0, make(0x30, der(2, [1]), der(0x31), make(0x30, DATA, make(0xa0, octets)), der(0x31))),
	);
};

const INNER = [
	'Content-Type: multipart/mixed; boundary="i"',
	'',
	'--i',
	'Content-Type: text/plain',
	'',
	'The signed text.',
	'--i',
	'Content-Type: text/csv; name="a.csv"',
	'Content-Disposition: attachment; filename="a.csv"',
	'',
	'1,2',
	'--i--',
].join('\r\n');

const opaque = (bytes: Uint8Array, extra = '') =>
	utf8(
		`Subject: S\r\nContent-Type: application/pkcs7-mime; name="smime.p7m"${extra}\r\nContent-Transfer-Encoding: base64\r\nContent-Disposition: attachment; filename="smime.p7m"\r\n\r\n${encodeBase64(bytes)}`,
	);

describe('S/MIME content', () => {
	it('reads signed data with definite, indefinite and split encodings', () => {
		for (const bytes of [
			signedData(utf8(INNER)),
			signedData(utf8(INNER), ber),
			signedData(utf8(INNER), ber, 7),
		]) {
			const result = readSmime(bytes);
			expect(result.kind === 'signed' && new TextDecoder().decode(result.content)).toBe(INNER);
		}
	});

	it('tells encrypted from unreadable, and never throws', () => {
		expect(readSmime(ber(0x30, ENVELOPED, ber(0xa0)))).toEqual({ kind: 'encrypted' });
		expect(readSmime(der(0x30, COMPRESSED))).toEqual({ kind: 'unreadable' });
		const bytes = signedData(utf8(INNER));
		for (let length = 0; length < 60; length++)
			expect(readSmime(bytes.subarray(0, length)).kind).toBe('unreadable');
		// Signed data without content: a signature of something else.
		expect(
			readSmime(der(0x30, SIGNED, der(0xa0, der(0x30, der(2, [1]), der(0x31), der(0x30, DATA))))),
		).toEqual({ kind: 'unreadable' });
	});

	it('prints opaque signed mail, and says that the signature was not checked', async () => {
		const message = parseEml(opaque(signedData(utf8(INNER), ber, 50)));
		expect(message.body.text?.trim()).toBe('The signed text.');
		expect(message.attachments.map(({ name }) => name)).toEqual(['smime.p7m', 'a.csv']);
		expect(message.notices).toEqual([{ kind: 'signed' }]);
		const { page, result } = await printHtml('', {}, message);
		const text = page.spans.map((span) => span.text).join(' ');
		expect(text).toContain('Note:');
		expect(text).toContain('the signature was not checked');
		expect(result.report.omitted).toContainEqual({
			kind: 'not-interpreted',
			reason: 'Digitally signed; the signature was not checked.',
		});
		expect((await exportEmailHtml(message)).html).toContain('the signature was not checked');
	});

	it('reads signed text without a MIME header', () => {
		expect(parseEml(opaque(signedData(utf8('Only text.')))).body.text).toBe('Only text.');
	});

	it('reads clear-signed mail and lists its signature', () => {
		const message = parseEml(
			utf8(
				`Subject: S\r\nContent-Type: multipart/signed; boundary="s"; protocol="application/pkcs7-signature"\r\n\r\n--s\r\n${INNER}\r\n--s\r\nContent-Type: application/pkcs7-signature; name="smime.p7s"\r\n\r\nx\r\n--s--`,
			),
		);
		expect(message.body.text?.trim()).toBe('The signed text.');
		expect(message.notices).toEqual([{ kind: 'signed' }]);
		expect(message.attachments.map(({ name }) => name)).toEqual(['a.csv', 'smime.p7s']);
	});

	it('says that encrypted and unreadable content is there', () => {
		expect(parseEml(opaque(der(0x30, ENVELOPED))).notices).toEqual([{ kind: 'encrypted' }]);
		expect(parseEml(opaque(Uint8Array.of(1, 2))).notices).toEqual([{ kind: 'unreadable' }]);
		const named = (name: string, bytes: Uint8Array) =>
			parseEml(
				utf8(
					`Subject: S\r\nContent-Type: application/octet-stream; name="${name}"\r\nContent-Transfer-Encoding: base64\r\n\r\n${encodeBase64(bytes)}`,
				),
			);
		expect(named('smime.p7m', der(0x30, ENVELOPED)).notices).toEqual([{ kind: 'encrypted' }]);
		expect(named('Contract.P7M', der(0x30, ENVELOPED)).notices).toEqual([{ kind: 'encrypted' }]);
		expect(named('smime.p7m', signedData(utf8(INNER))).body.text).toBe('The signed text.');
		// A signed document is a file of its own, not the message.
		const contract = named('contract.pdf.p7m', signedData(utf8('%PDF-1.7')));
		expect([contract.notices, contract.body]).toEqual([undefined, {}]);
		const pgp = 'Content-Type: multipart/encrypted; boundary="b"\r\n\r\n--b\r\n\r\nx\r\n--b--';
		expect(parseEml(utf8(pgp)).notices).toEqual([{ kind: 'encrypted' }]);
	});

	it('stops at the depth limit when signed data holds signed data', () => {
		let bytes = utf8('x');
		for (let level = 0; level < 20; level++) bytes = signedData(opaque(bytes)) as typeof bytes;
		expect(() => parseEml(opaque(bytes))).toThrow(EmailLimitError);
	});
});

describe('S/MIME in an Outlook message', () => {
	const msg = (kind: string, bytes: Uint8Array) =>
		parseMsg(
			buildMsg({
				props: [
					{ id: 0x001a, unicode: kind },
					{ id: 0x1000, unicode: 'Outlook copy' },
				],
				attachments: [
					{
						props: [
							{ id: 0x3705, int: 1 },
							{ id: 0x3707, unicode: 'smime.p7m' },
							{ id: 0x3701, binary: bytes },
						],
					},
				],
			}),
		);

	it('reads both signed forms and names an encrypted one', () => {
		const clear = `Content-Type: multipart/signed; boundary="s"\r\n\r\n--s\r\n${INNER}\r\n--s--`;
		for (const message of [
			msg('IPM.Note.SMIME.MultipartSigned', utf8(clear)),
			msg('IPM.Note.SMIME', signedData(utf8(INNER))),
		]) {
			expect(message.body.text?.trim()).toBe('The signed text.');
			expect(message.notices).toEqual([{ kind: 'signed' }]);
			expect(message.attachments.map(({ name }) => name)).toEqual(['smime.p7m', 'a.csv']);
		}
		const encrypted = msg('IPM.Note.SMIME', der(0x30, ENVELOPED));
		expect(encrypted.notices).toEqual([{ kind: 'encrypted' }]);
		expect(encrypted.body.text).toBe('Outlook copy');
		expect(msg('IPM.Note.SMIME', utf8('junk')).notices).toEqual([{ kind: 'unreadable' }]);
		// Of another class, the message keeps its own body.
		const plain = msg('IPM.Note', signedData(utf8(INNER)));
		expect(plain.body.text).toBe('Outlook copy');
		expect(plain.notices).toEqual([{ kind: 'unreadable' }]);
		expect(msg('IPM.Note', der(0x30, ENVELOPED)).notices).toEqual([{ kind: 'encrypted' }]);
	});

	it('says that a protected message is there when its attachments do not fit the class', () => {
		const file = (name: string, bytes: Uint8Array) => ({
			props: [
				{ id: 0x3705, int: 1 },
				{ id: 0x3707, unicode: name },
				{ id: 0x3701, binary: bytes },
			],
		});
		const read = (...attachments: ReturnType<typeof file>[]) =>
			parseMsg(buildMsg({ props: [{ id: 0x001a, unicode: 'IPM.Note.SMIME' }], attachments }));
		expect(read().notices).toEqual([{ kind: 'unreadable' }]);
		const other = file('a.txt', utf8('a'));
		expect(read(other, other).notices).toEqual([{ kind: 'unreadable' }]);
		expect(read(other, file('smime.p7m', der(0x30, ENVELOPED))).notices).toEqual([
			{ kind: 'encrypted' },
		]);
		expect(read(other, file('smime.p7m', signedData(utf8(INNER)))).body.text?.trim()).toBe(
			'The signed text.',
		);
	});

	it('names an embedded OLE object on the page', async () => {
		const message = parseMsg(
			buildMsg({
				props: [{ id: 0x1000, unicode: 'x' }],
				attachments: [
					{
						props: [
							{ id: 0x3705, int: 6 },
							{ id: 0x3001, unicode: 'Bitmap Image' },
						],
						ole: Uint8Array.of(1),
					},
				],
			}),
		);
		expect(message.notices).toEqual([{ kind: 'ole-object', name: 'Bitmap Image' }]);
		const { page } = await printHtml('', {}, message);
		expect(page.spans.map((span) => span.text).join(' ')).toContain(
			'Embedded objects are not shown: Bitmap Image.',
		);
	});
});
