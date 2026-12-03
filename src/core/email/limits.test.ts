import { describe, expect, it } from 'vitest';
import { parseEml } from './eml';
import { EmailLimitError, type EmailLimitCode } from './limits';
import { parseMsg } from './msg';
import { buildMsg, type MsgSpec } from './test-support/msg-builder';

const encode = (text: string) => new TextEncoder().encode(text);

const codeOf = (run: () => unknown): EmailLimitCode | undefined => {
	try {
		run();
	} catch (error) {
		if (error instanceof EmailLimitError) return error.code;
		throw error;
	}
	return undefined;
};

/** Multiparts nested `depth` levels deep. */
function nestedMultipart(depth: number): string {
	let body = 'Content-Type: text/plain\r\n\r\ncore';
	for (let level = 0; level < depth; level++)
		body = `Content-Type: multipart/mixed; boundary="b${level}"\r\n\r\n--b${level}\r\n${body}\r\n--b${level}--`;
	return `Subject: deep\r\n${body}`;
}

/** One multipart with `count` small attachments. */
function manyAttachments(count: number): string {
	const part = (index: number) =>
		`--b\r\nContent-Type: application/octet-stream\r\nContent-Disposition: attachment; filename="f${index}.bin"\r\n\r\nx\r\n`;
	return `Subject: many\r\nContent-Type: multipart/mixed; boundary="b"\r\n\r\n${Array.from({ length: count }, (_, index) => part(index)).join('')}--b--\r\n`;
}

describe('email limits', () => {
	it('refuses input over the size limit', () => {
		expect(
			codeOf(() => parseEml(encode('Subject: x\r\n\r\nbody'), { limits: { maxInputBytes: 8 } })),
		).toBe('input-size');
	});

	it('refuses multiparts nested past the depth limit', () => {
		expect(codeOf(() => parseEml(encode(nestedMultipart(16))))).toBeUndefined();
		expect(codeOf(() => parseEml(encode(nestedMultipart(17))))).toBe('depth');
	});

	it('refuses more parts or attachments than allowed', () => {
		expect(codeOf(() => parseEml(encode(manyAttachments(501))))).toBe('attachments');
		expect(codeOf(() => parseEml(encode(manyAttachments(20)), { limits: { maxParts: 10 } }))).toBe(
			'parts',
		);
	});

	it('refuses output past the decoded size limit', () => {
		const eml = `Subject: big\r\nContent-Type: text/plain\r\n\r\n${'y'.repeat(2000)}`;
		expect(codeOf(() => parseEml(encode(eml), { limits: { maxDecodedBytes: 1000 } }))).toBe(
			'decoded-size',
		);
	});

	it('stops scanning a header section past its limit', () => {
		const eml = `Subject: ${'z'.repeat(5000)}\r\nX: y`;
		expect(codeOf(() => parseEml(encode(eml), { limits: { maxHeaderBytes: 1024 } }))).toBe(
			'header-size',
		);
	});

	it('refuses too many recipients', () => {
		const to = Array.from({ length: 30 }, (_, index) => `u${index}@example.test`).join(', ');
		expect(
			codeOf(() => parseEml(encode(`To: ${to}\r\n\r\n`), { limits: { maxRecipients: 20 } })),
		).toBe('recipients');
	});

	it('applies the same limits to .msg files and their embedded messages', () => {
		let spec: MsgSpec = { props: [{ id: 0x0037, unicode: 'leaf' }] };
		for (let level = 0; level < 4; level++)
			spec = {
				props: [{ id: 0x0037, unicode: `level ${level}` }],
				attachments: [{ props: [{ id: 0x3705, int: 5 }], embedded: spec }],
			};
		const bytes = buildMsg(spec);
		expect(codeOf(() => parseMsg(bytes))).toBeUndefined();
		expect(codeOf(() => parseMsg(bytes, { limits: { maxDepth: 3 } }))).toBe('depth');
		expect(codeOf(() => parseMsg(bytes, { limits: { maxAttachments: 3 } }))).toBe('attachments');
		expect(codeOf(() => parseMsg(bytes, { limits: { maxParts: 5 } }))).toBe('parts');
	});
});
