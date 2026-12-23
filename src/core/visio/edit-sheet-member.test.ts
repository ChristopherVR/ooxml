import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle } from './test-fixtures';

const f = (name: string, value: string | number, formula: string) =>
	`<Cell N="${name}" V="${value}" F="${formula}"/>`;
const box = (x: number, extra = '') =>
	`${cell('PinX', x)}${cell('PinY', 1)}${cell('Width', 1)}${cell('Height', 1)}${f('LocPinX', 0.5, 'Width*0.5')}${f('LocPinY', 0.5, 'Height*0.5')}${extra}${rectangle}`;
const user = (name: string, value: string) => `<Row N="${name}">${value}</Row>`;
const link = `<Section N="Hyperlink"><Row N="Row_1">${cell('Description', 'Old')}${cell('Address', 'https://example.com/')}${cell('SubAddress', '')}${cell('NewWindow', 0)}</Row></Section>`;
const thin = `${cell('LinePattern', 1)}${f('LineWeight', 0.01, 'User.Weight')}<Section N="User">${user('Weight', cell('Value', 0.01))}${user('Kept', f('Value', 1, 'GUARD(1)'))}</Section>`;
const source = (layer = '') =>
	fixture({
		pages: [
			{
				id: '0',
				pageCells: `<Section N="Layer"><Row IX="0">${cell('Name', 'Fixed')}${cell('Visible', 1)}${cell('Lock', 1)}</Row></Section>`,
				contents:
					`<Shapes><Shape ID="4" Type="Group">${box(3, f('LineWeight', 0.02, 'Sheet.5!User.Weight*2') + link)}` +
					`<Shapes><Shape ID="5" Type="Shape">${box(0.5, thin + layer)}</Shape>` +
					`<Shape ID="6" Type="Shape">${box(0.5, f('LineWeight', 0.01, 'Sheet.5!LineWeight'))}</Shape></Shapes></Shape></Shapes>`,
			},
		],
	});
const set = (name: string, formula: string, shapeId = '5'): VisioEdit => ({
	type: 'set-sheet-cell',
	pageId: '0',
	shapeId,
	cell: name,
	formula,
});
const refusal = async (edit: VisioEdit, layer?: string) =>
	editVsdx(await source(layer), [edit]).then(
		() => 'accepted',
		(error: Error) => error.message,
	);

it('changes a cell of a shape in a group, and what the group reads from it', async () => {
	const { bytes } = await editVsdx(await source(), [set('User.Weight', '0.05')]);
	const xml = await (await JSZip.loadAsync(bytes)).file('visio/pages/page1.xml')!.async('string');
	expect([...xml.matchAll(/N="LineWeight" V="([^"]+)"/g)].map((match) => match[1])).toEqual([
		'0.1',
		'0.05',
		'0.05',
	]);
	const again = await editVsdx(bytes, [set('LinePattern', '2')]);
	expect((await parseVsdx(again.bytes)).pages[0]!.shapes[0]!.children).toHaveLength(2);
});

it.each([
	['PinX', '1 in', /placed, sized and drawn on the drawing/],
	['Width', '2 in', /placed, sized and drawn on the drawing/],
	['User.Kept', '2', /GUARD/],
])('refuses %s of a shape in a group with the reason', async (name, formula, reason) => {
	expect(await refusal(set(name, formula))).toMatch(reason);
});

it('leaves a shape in a group alone while its layer is locked', async () => {
	expect(await refusal(set('LinePattern', '2'), cell('LayerMember', '0'))).toMatch(/lock/i);
});

it('changes the text and the flags of a hyperlink', async () => {
	const { bytes } = await editVsdx(await source(), [
		set('Hyperlink.Row_1.Address', '"https://example.org/plan"', '4'),
		set('Hyperlink.Row_1.Description', '"Plan"', '4'),
		set('Hyperlink.Row_1.NewWindow', 'TRUE', '4'),
	]);
	expect((await parseVsdx(bytes)).pages[0]!.shapes[0]!.hyperlinks).toMatchObject([
		{ address: 'https://example.org/plan', description: 'Plan', newWindow: true },
	]);
	expect(await refusal(set('Hyperlink.Row_1.Address', 'https', '4'))).toMatch(/in quotes/);
});

it('stores an unsafe address as text that nothing opens', async () => {
	const { bytes } = await editVsdx(await source(), [
		set('Hyperlink.Row_1.Address', '"javascript:alert(1)"', '4'),
	]);
	expect((await parseVsdx(bytes)).pages[0]!.shapes[0]!.hyperlinks?.[0]?.target).toMatchObject({
		kind: 'unresolved',
	});
});
