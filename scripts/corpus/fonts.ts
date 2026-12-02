import { readFile } from 'node:fs/promises';
import { dirname, resolve } from 'node:path';
import type { StaticPdfFontOptions } from '../../src/core/pdf/write';

export async function readFonts(file: string): Promise<NonNullable<StaticPdfFontOptions['fonts']>> {
	const manifest: unknown = JSON.parse(await readFile(file, 'utf8'));
	if (!Array.isArray(manifest)) throw new Error('The font manifest needs an array of font faces.');
	return Promise.all(
		manifest.map(async (entry: unknown) => {
			if (
				!entry ||
				typeof entry !== 'object' ||
				!('file' in entry) ||
				typeof entry.file !== 'string' ||
				!('family' in entry) ||
				typeof entry.family !== 'string'
			)
				throw new Error('Each font face needs a file and a family.');
			return {
				data: await readFile(resolve(dirname(file), entry.file)),
				family: entry.family,
				bold: 'bold' in entry && entry.bold === true,
				italic: 'italic' in entry && entry.italic === true,
			};
		}),
	);
}
