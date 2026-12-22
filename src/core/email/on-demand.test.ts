import { afterEach, describe, expect, it, vi } from 'vitest';

const message = {
	format: 'eml' as const,
	subject: 'x',
	to: [],
	cc: [],
	bcc: [],
	headers: [],
	body: { text: 'x' },
	attachments: [
		{ name: 'a.xlsx', mimeType: '', bytes: Uint8Array.of(1), inline: false },
		{ name: 'b.docx', mimeType: '', bytes: Uint8Array.of(1), inline: false },
	],
	warnings: [],
};
const failing = () => {
	throw new Error('network');
};

afterEach(() => {
	vi.resetModules();
	vi.doUnmock('./pdf-render');
	vi.doUnmock('./html-document');
	vi.doUnmock('../xlsx/load/index');
});

describe('a part that cannot be loaded', () => {
	it('rejects the export with a message that says so', async () => {
		vi.doMock('./pdf-render', failing);
		vi.doMock('./html-document', failing);
		const { exportEmailHtml, exportEmailPdf } = await import('./index');
		await expect(exportEmailPdf(message)).rejects.toThrow(
			'The e-mail printer could not be loaded.',
		);
		await expect(exportEmailHtml(message)).rejects.toThrow(
			'The e-mail HTML writer could not be loaded.',
		);
	});

	it('is named as the reason a file is left out, not as damage to the file', async () => {
		vi.doMock('../xlsx/load/index', failing);
		const { exportEmailPdf } = await import('./index');
		const { report } = await exportEmailPdf(message, { appendAttachments: true });
		expect(report.appended?.map(({ reason }) => reason)).toEqual([
			'the part of the program that prints it could not be loaded',
			'the file is damaged, too large or could not be printed',
		]);
	});
});
