import { parseVsdx } from '../../../visio/parser';
import {
	cell,
	fixture,
	relation,
	relations,
	section,
	shape,
	xml,
} from '../../../visio/test-fixtures';
import { generatedTheme, themeRelationship, themeSelectors } from '../../../visio/theme-fixtures';
import type { SecurityCase } from '../case';

/** Distinct digits, so that the archive stays under the limit on how far a part may be packed. */
const digits = (index: number) => ((index * 7_919_317 + 104_729) % 0x1000000).toString(16);

/** Many shapes, each with a Quick Style color of its own, that share the formats of one long theme. */
async function drawing(theme: string, shapes: number): Promise<Uint8Array> {
	const themed = ['FillForegnd', 'FillPattern', 'FillGradientEnabled', 'ShdwPattern', 'GlowSize'];
	const style =
		themeSelectors() +
		themed.map((name) => cell(name, 'Themed', 'THEMEVAL()')).join('') +
		section('FillGradient', '');
	return fixture({
		document: `<StyleSheets><StyleSheet ID="0">${style}</StyleSheet></StyleSheets>`,
		pages: [
			{
				id: '0',
				contents: `<Shapes>${Array.from({ length: shapes }, (_, index) =>
					shape(
						String(index + 1),
						cell('PinX', `0.${parseInt(digits(index), 16)}`) +
							cell('PinY', `0.${parseInt(digits(index + shapes), 16)}`) +
							cell('Width', 1) +
							cell('Height', 1) +
							cell('QuickStyleFillColor', index % 9) +
							cell('QuickStyleEffectsMatrix', 1),
					),
				).join('')}</Shapes>`,
			},
		],
		edit: (zip) => {
			zip.file(
				'visio/_rels/document.xml.rels',
				relations(
					relation('rId1', 'pages', 'pages/pages.xml') +
						`<Relationship Id="theme" Type="${themeRelationship}" Target="theme/theme1.xml"/>`,
				),
			);
			zip.file('visio/theme/theme1.xml', theme);
			const schemes = ['Color', 'Effect', 'Connector'].map((name) =>
				cell(`${name}SchemeIndex`, 1287),
			);
			zip.file(
				'visio/pages/pages.xml',
				xml(
					'Pages',
					`<Page ID="0"><PageSheet>${cell('PageWidth', 8)}${cell('PageHeight', 10)}${schemes.join('')}</PageSheet><Rel r:id="rId1"/></Page>`,
				),
			);
		},
	});
}

// Each shape used to walk the whole format its Quick Style matrix picks, so the time to open a
// drawing grew with the number of shapes times the length of the theme's lists.
export const cases: readonly SecurityCase[] = [
	{
		name: 'a long gradient of a theme is read once, not for every shape that uses it',
		limits: { ms: 3000, heapMb: 512 },
		run: async () => {
			const stops = Array.from(
				{ length: 30_000 },
				(_, index) =>
					`<a:gs pos="${index * 3}"><a:srgbClr val="${digits(index).padStart(6, '0')}"/></a:gs>`,
			);
			const fill = `<a:gradFill><a:gsLst>${stops.join('')}</a:gsLst><a:lin ang="0"/></a:gradFill>`;
			const theme = generatedTheme({ colorId: 1287, effectId: 1287, fill });
			const { pages } = await parseVsdx(await drawing(theme, 6_000));
			const { shapes } = pages[0]!;
			return [shapes.length, shapes.filter(({ style }) => style.fillGradient).length];
		},
		expected: [6_000, 6_000],
	},
	{
		name: 'a long effect style of a theme is read once, not for every shape that uses it',
		limits: { ms: 3000, heapMb: 512 },
		run: async () => {
			const glows = Array.from(
				{ length: 30_000 },
				(_, index) =>
					`<a:glow rad="${index + 9525}"><a:srgbClr val="${digits(index).padStart(6, '0')}"/></a:glow>`,
			);
			const style = `<a:effectStyle><a:effectLst>${glows.join('')}</a:effectLst></a:effectStyle>`;
			const theme = generatedTheme({ colorId: 1287, effectId: 1287 }).replace(
				'</a:fmtScheme>',
				`<a:effectStyleLst>${style}</a:effectStyleLst></a:fmtScheme>`,
			);
			const { pages } = await parseVsdx(await drawing(theme, 6_000));
			const { shapes } = pages[0]!;
			return [shapes.length, shapes.filter(({ style: { glow } }) => glow).length];
		},
		expected: [6_000, 6_000],
	},
];
