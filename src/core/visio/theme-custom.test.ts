import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { cell } from './test-fixtures';
import { generatedTheme, themeFixture } from './theme-fixtures';

const guid = '{29E25617-0048-0000-8E40-00608CF305B2}';
const other = '{76A0187B-004B-0000-8E40-00608CF305B2}';
const theme = generatedTheme({ colorId: 65535 }).replace(
	'schemeEnum="65535"',
	`schemeEnum="65535" schemeGUID="${guid}"`,
);
const colors = (id: string) => cell('ColorSchemeIndex', 65535, `USE(${id})*0+65535`);
const fill = async (options: Parameters<typeof themeFixture>[0]) =>
	(await parseVsdx(await themeFixture({ theme, ...options }))).pages[0]!.shapes[0]!.style.fill;

it('paints with the colours of a theme made by the user, which its unique ID names', async () => {
	expect(await fill({ contents: colors(guid) })).toBe('#123456');
	expect(await fill({ contents: colors(guid.toLowerCase()) })).toBe('#123456');
	expect(await fill({ contents: colors(other) })).not.toBe('#123456');
	expect(await fill({ contents: cell('ColorSchemeIndex', 65535) })).not.toBe('#123456');
});

it('inherits such a theme from the page', async () => {
	const page = (id: string) => ({
		contents: cell('ColorSchemeIndex', 65534),
		pageCells: colors(id),
	});
	expect(await fill(page(guid))).toBe('#123456');
	expect(await fill(page(other))).not.toBe('#123456');
});

it('paints the quick style colors of such a theme as Visio does', async () => {
	const file = new URL('./__fixtures__/custom-theme-native.vsdx', import.meta.url);
	const { pages } = await parseVsdx(readFileSync(file));
	const accents = ['#8e44ad', '#f39c12', '#16a085', '#c0392b', '#2c3e50', '#7fb800'];
	const fills = pages[0]!.shapes.map(({ style }) => style.fill.toLowerCase());
	expect(fills.slice(0, 6)).toEqual(accents);
	expect(fills.slice(7)).toEqual(['#feffff', ...accents]);
});
