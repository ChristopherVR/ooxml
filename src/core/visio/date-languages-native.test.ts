import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';

it('writes dates in the language of their text, as Visio does', async () => {
	const file = new URL('./__fixtures__/date-languages-native.vsdx', import.meta.url);
	const { pages } = await parseVsdx(readFileSync(file));
	const [, ...shown] = pages[0]!.shapes.map(({ name, text }) => [name, text.plainText]);
	expect(shown).toEqual([
		['ru-RU', '12 июля 2013 г.'],
		['de-DE', 'Freitag, 12. Juli 2013'],
		['fr-FR', 'vendredi 12 juillet 2013'],
		['pl-PL', '12 lipca 2013'],
		['es-ES', '12 de julio de 2013'],
		['en-US', 'July 12, 2013'],
	]);
});
