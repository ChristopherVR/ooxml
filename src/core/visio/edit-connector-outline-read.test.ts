import { expect, it } from 'vitest';
import { outlineReaders } from './edit-connector-outline-read';
import { masterTemplate } from './edit-text-scope';
import { VisioPackage } from './package';
import { visioXml } from './parts';
import { attribute, children } from './sheet';
import { fixture, shape } from './test-fixtures';

const cell = (name: string, value: number) => `<Cell N="${name}" V="${value}"/>`;

it('looks for an outline by the own style of an instance before the cells of its master', async () => {
	const box = `${cell('Width', 2)}${cell('Height', 1)}${cell('LinePattern', 1)}${cell('FillPattern', 0)}<Section N="Geometry" IX="0"><Row T="RelMoveTo" IX="1">${cell('X', 0)}${cell('Y', 0)}</Row><Row T="RelLineTo" IX="2">${cell('X', 1)}${cell('Y', 0)}</Row><Row T="RelLineTo" IX="3">${cell('X', 1)}${cell('Y', 1)}</Row><Row T="RelLineTo" IX="4">${cell('X', 0)}${cell('Y', 0)}</Row></Section>`;
	const bytes = await fixture({
		document: `<StyleSheets><StyleSheet ID="0"/><StyleSheet ID="5" LineStyle="0">${cell('LinePattern', 0)}</StyleSheet></StyleSheets>`,
		masters: [{ id: '2', shapes: shape('6', box, 'Type="Shape"') }],
		pages: [
			{
				id: '0',
				contents:
					'<Shapes><Shape ID="1" Type="Shape" Master="2"/><Shape ID="3" Type="Shape" Master="2" LineStyle="5"/></Shapes>',
			},
		],
	});
	const pkg = await VisioPackage.open(bytes);
	const root = await visioXml(pkg, 'visio/pages/page1.xml', 'PageContents');
	const readers = await outlineReaders(pkg, [['0', root]], masterTemplate(pkg), () => {});
	const drawn = children(children(root, 'Shapes')[0]!, 'Shape').map((node) => [
		attribute(node, 'ID'),
		readers.get(root)!.drawn(node, [1, 0, 0, 1, 0, 0]).length,
	]);
	expect(drawn).toEqual([
		['1', 1],
		['3', 0],
	]);
});
