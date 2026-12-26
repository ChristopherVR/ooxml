import { escapeXmlAttr } from '../opc/signature/xml-utils';
import { finiteNumberText } from '../units/finite';
import { fixture, shape } from './test-fixtures';
import type { VisioPage, VisioShape } from './model';
import { visioPointGlue } from './edit-connector-glue';

export const c = (name: string, value: string | number, formula = '', unit = '') =>
	`<Cell N="${escapeXmlAttr(name)}" V="${escapeXmlAttr(String(value))}"${unit ? ` U="${escapeXmlAttr(unit)}"` : ''}${formula ? ` F="${escapeXmlAttr(formula)}"` : ''}/>`;
export const row = (index: number, type: string, cells: string) =>
	`<Row T="${escapeXmlAttr(type)}" IX="${finiteNumberText(index)}">${cells}</Row>`;

/** A 2-D master, one inch by three quarters, with a connection point on each side. */
const BOX =
	c('PinX', 2) +
	c('PinY', 2) +
	c('Width', 1) +
	c('Height', 0.75) +
	c('LocPinX', 0.5, 'Width*0.5') +
	c('LocPinY', 0.375, 'Height*0.5') +
	c('Angle', 0) +
	c('ObjType', 1) +
	`<Section N="Connection">${row(0, 'Connection', c('X', 0) + c('Y', 0.375, 'Height*0.5'))}${row(1, 'Connection', c('X', 1, 'Width') + c('Y', 0.375, 'Height*0.5'))}</Section>` +
	`<Section N="Geometry" IX="0">${row(1, 'MoveTo', c('X', 0, 'Width*0') + c('Y', 0, 'Height*0'))}${row(2, 'LineTo', c('X', 1, 'Width*1') + c('Y', 0, 'Height*0'))}${row(3, 'LineTo', c('X', 1, 'Width*1') + c('Y', 0.75, 'Height*1'))}${row(4, 'LineTo', c('X', 0, 'Width*0') + c('Y', 0.75, 'Height*1'))}${row(5, 'LineTo', c('X', 0, 'Geometry1.X1') + c('Y', 0, 'Geometry1.Y1'))}</Section>`;

/**
 * The box form of a line master, as the Connectors stencil's Angled connector is built (recorded
 * with scripts/office/visio/record-visio-stencil-line.ps1): the box spans the ends, a flip flag turns it.
 */
export const BOX_LINE = (pinX = 'GUARD((BeginX+EndX)/2)') =>
	c('PinX', 1.5, pinX) +
	c('PinY', 1.5, 'GUARD((BeginY+EndY)/2)') +
	c('Width', 1.2, 'GUARD(EndX-BeginX)') +
	c('Height', 1.6, 'GUARD(ABS(EndY-BeginY))') +
	c('LocPinX', 0.6, 'Width*0.5') +
	c('LocPinY', 0.8, 'Height*0.5') +
	c('Angle', 0, '', 'DEG') +
	c('FlipX', 0, 'GUARD(0)') +
	c('FlipY', 1, 'GUARD(BeginY>EndY)') +
	c('BeginX', 1) +
	c('BeginY', 2) +
	c('EndX', 2) +
	c('EndY', 1) +
	c('ObjType', 2) +
	`<Section N="Geometry" IX="0">${c('NoFill', 1)}${row(1, 'MoveTo', c('X', 0, 'Width*0') + c('Y', 0, 'Height*0'))}${row(2, 'LineTo', c('X', 1.2, 'Width*1') + c('Y', 1.6, 'Height*1'))}</Section>`;
/** The rotated form: the run's length, and its angle from the ends. */
export const ROTATED_LINE =
	c('PinX', 1.5, '(BeginX+EndX)/2') +
	c('PinY', 1.5, '(BeginY+EndY)/2') +
	c('Width', 1.414213562373095, 'SQRT((EndX-BeginX)^2+(EndY-BeginY)^2)') +
	c('Height', 0) +
	c('LocPinX', 0.7071067811865475, 'Width*0.5') +
	c('LocPinY', 0, 'Height*0.5') +
	c('Angle', -Math.PI / 4, 'ATAN2(EndY-BeginY,EndX-BeginX)') +
	c('FlipX', 0) +
	c('FlipY', 0) +
	c('BeginX', 1) +
	c('BeginY', 2) +
	c('EndX', 2) +
	c('EndY', 1) +
	c('ObjType', 2) +
	`<Section N="Geometry" IX="0">${c('NoFill', 1)}${row(1, 'MoveTo', c('X', 0, 'Width*0') + c('Y', 0, 'Height*0.5'))}${row(2, 'LineTo', c('X', 1.414213562373095, 'Width*1') + c('Y', 0, 'Height*0.5'))}</Section>`;

const box = (id: string, x: number, y: number) =>
	shape(id, c('PinX', x) + c('PinY', y), 'Type="Shape" Master="2"');
/** The box line as Visio saves it from (2.5,6) to (5.5,4): glued to the right of 1 and the left of 2. */
export const GLUED =
	c('PinX', 4, 'Inh', 'IN') +
	c('PinY', 5, 'Inh', 'IN') +
	c('Width', 3, 'Inh', 'IN') +
	c('Height', 2, 'Inh', 'IN') +
	c('LocPinX', 1.5, 'Inh', 'IN') +
	c('LocPinY', 1, 'Inh', 'IN') +
	c('BeginX', 2.5, visioPointGlue('1', 1), 'IN') +
	c('BeginY', 6, visioPointGlue('1', 1), 'IN') +
	c('EndX', 5.5, visioPointGlue('2', 0), 'IN') +
	c('EndY', 4, visioPointGlue('2', 0), 'IN') +
	`<Section N="Geometry" IX="0">${row(2, 'LineTo', c('X', 3, 'Inh', 'IN') + c('Y', 2, 'Inh', 'IN'))}</Section>`;
const CONNECTS =
	'<Connects><Connect FromSheet="3" FromCell="EndX" FromPart="12" ToSheet="2" ToCell="Connections.X1" ToPart="100"/><Connect FromSheet="3" FromCell="BeginX" FromPart="9" ToSheet="1" ToCell="Connections.X2" ToPart="101"/></Connects>';
/** Two boxes joined by one line of the master under test. */
export const lineDrawing = (
	options: { master?: string; connector?: string; connects?: string; page?: string } = {},
) =>
	fixture({
		masters: [
			{ id: '2', shapes: shape('5', BOX, 'Type="Shape"') },
			{ id: '4', shapes: shape('5', options.master ?? BOX_LINE(), 'Type="Shape"') },
		],
		pages: [
			{
				id: '0',
				contents: `<Shapes>${options.page ?? box('1', 2, 6) + box('2', 6, 4)}${shape('3', options.connector ?? GLUED, 'Type="Shape" Master="4"')}</Shapes>${options.connects ?? CONNECTS}`,
			},
		],
	});

const LENGTH = Math.hypot(3, 2);
const TURNED =
	c('PinX', 4, 'Inh', 'IN') +
	c('PinY', 5, 'Inh', 'IN') +
	c('Width', LENGTH, 'Inh', 'IN') +
	c('LocPinX', LENGTH / 2, 'Inh', 'IN') +
	c('Angle', Math.atan2(-2, 3), 'Inh');
const ENDS = GLUED.slice(GLUED.indexOf('<Cell N="BeginX"'), GLUED.indexOf('<Section'));
const runRows = (y: number) =>
	`${row(1, 'MoveTo', c('X', 0, 'Inh') + c('Y', y, 'Inh'))}${row(2, 'LineTo', c('X', LENGTH, 'Inh') + c('Y', y, 'Inh'))}`;
/** Two rails beside the run, as a double line of a stencil draws them. */
export const DOUBLE_LINE = ROTATED_LINE.replace(c('ObjType', 2), c('ObjType', 0)).replace(
	/<Section N="Geometry".*<\/Section>/,
	['Height*0.5+0.05', 'Height*0.5-0.05']
		.map(
			(y, index) =>
				`<Section N="Geometry" IX="${index}">${c('NoFill', 1)}${row(1, 'MoveTo', c('X', 0, 'Width*0') + c('Y', 0.05 - index * 0.1, y))}${row(2, 'LineTo', c('X', 1.414213562373095, 'Width*1') + c('Y', 0.05 - index * 0.1, y))}</Section>`,
		)
		.join(''),
);
const section = (index: number, y: number) =>
	`<Section N="Geometry" IX="${index}">${runRows(y)}</Section>`;

/** The turned form as saved over the run of `GLUED`, with one path at each distance from the run. */
export const turnedLine = (...offsets: number[]) =>
	TURNED + ENDS + offsets.map((y, index) => section(index, y)).join('');

/** The points a shape is drawn through on the page, whatever groups it sits in. */
export function drawnPoints(page: VisioPage, id: string): number[][] {
	const find = (shapes: readonly VisioShape[], trail: VisioShape[]): VisioShape[] | undefined => {
		for (const item of shapes) {
			const found = item.id === id ? [...trail, item] : find(item.children, [...trail, item]);
			if (found) return found;
		}
		return undefined;
	};
	const chain = find(page.shapes, [])!;
	return chain.at(-1)!.geometry.flatMap(({ path }) =>
		[...path.matchAll(/[ML]\s*([-\d.eE+]+)[\s,]+([-\d.eE+]+)/g)].map((match) => {
			let point = [Number(match[1]), Number(match[2])];
			for (const { transform: m } of [...chain].reverse())
				point = [
					m[0] * point[0]! + m[2] * point[1]! + m[4],
					m[1] * point[0]! + m[3] * point[1]! + m[5],
				];
			return point;
		}),
	);
}
