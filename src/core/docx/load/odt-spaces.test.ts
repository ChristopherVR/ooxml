import { strToU8, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { loadOdt } from './odt';

const NS = 'urn:oasis:names:tc:opendocument:xmlns:';
const odt = (body: string) =>
	zipSync({
		mimetype: [strToU8('application/vnd.oasis.opendocument.text'), { level: 0 }],
		'content.xml': strToU8(
			`<office:document-content xmlns:office="${NS}office:1.0" xmlns:text="${NS}text:1.0"><office:body><office:text>${body}</office:text></office:body></office:document-content>`,
		),
	});
const spaces = (count: number, times = 1) =>
	`<text:p>a${`<text:s text:c="${count}"/>`.repeat(times)}b</text:p>`;

it('keeps the spaces a paragraph asks for', async () => {
	const { model } = await loadOdt(odt(spaces(20)));
	const [block] = model.blocks;
	expect(block!.type === 'paragraph' && block!.runs.map(({ text }) => text).join('')).toBe(
		`a${' '.repeat(20)}b`,
	);
});

it('refuses a file whose space elements expand to millions', async () => {
	await expect(loadOdt(odt(spaces(65_536, 210)))).rejects.toThrow('too many spaces');
	await expect(loadOdt(odt(spaces(65_537)))).rejects.toThrow('space count');
});
