import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { expect, it } from 'vitest';
import { loadVisio, saveLegacyVsdCopy } from './load';

const directory = process.env.VISIO_NATIVE_VSD_TEXT_DIR;

it.skipIf(!directory)('reads and saves native VSD text without adding a paragraph', async () => {
	const original = await readFile(join(directory!, 'native-text.vsd'));
	const native = JSON.parse(await readFile(join(directory!, 'visible-text.json'), 'utf8')) as {
		id: number;
		text: string;
	}[];
	const opened = await loadVisio(original);
	expect(opened.format).toBe('vsd');
	expect(
		opened.pages[0]!.shapes.map((shape) => ({ id: Number(shape.id), text: shape.text.plainText })),
	).toEqual(native);
	const change = {
		type: 'replace-plain-text',
		pageId: '0',
		shapeId: '3',
		original: 'abc\n',
		text: 'xyz\n',
	} as const;
	const edited = await saveLegacyVsdCopy(original, change);
	const reopened = await loadVisio(edited);
	expect(reopened.pages[0]!.shapes[2]!.text.plainText).toBe('xyz\n');
	expect((await loadVisio(original)).pages[0]!.shapes[2]!.text.plainText).toBe('abc\n');
	for (const rejected of [
		{ ...change, original: 'abc\n\n' },
		{ ...change, text: 'too long\n' },
		{ ...change, text: 'xy\nz' },
	]) {
		await expect(saveLegacyVsdCopy(original, rejected)).rejects.toMatchObject({
			code: 'UNSUPPORTED_VSD_EDIT',
		});
	}
});
