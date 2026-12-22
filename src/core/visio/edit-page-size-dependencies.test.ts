import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { editVsdx } from './edit';
import { fixture, cell, shape } from './test-fixtures';

const command = { type: 'set-page-size' as const, pageId: '0', width: 6.25, height: 4.75 };
const pageCells =
	cell('DrawingSizeType', 3) +
	cell('DrawingResizeType', 0) +
	cell('PageScale', 1) +
	cell('DrawingScale', 1);
const otherPage = (name: string, qualifier: string) =>
	fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', cell('PinX', 1, `Pages[${qualifier}]!ThePage!PageWidth`))}</Shapes>`,
				pageCells,
			},
			{ id: '1', contents: '<Shapes/>', attributes: `NameU="${name}"`, pageCells },
		],
	});
it.each([
	['Page.1', 'Page.1'],
	['[x]', "'[x]'"],
	['A+B', 'A+B'],
	['Foo(1)', 'Foo(1)'],
])('keeps literal other-page names independent: %s', async (name, qualifier) => {
	const bytes = await otherPage(name, qualifier);
	expect((await editVsdx(bytes, [command])).changedParts).toEqual(['visio/pages/pages.xml']);
});
it('refuses an unquoted bracketed page name the qualifier reader cannot read', async () => {
	await expect(editVsdx(await otherPage('[x]', '[x]'), [command])).rejects.toMatchObject({
		code: 'EDIT_UNSUPPORTED_PAGE_SIZE_DEPENDENCY',
	});
});
it.each(['Page.1', 'A+B', 'Foo(1)'])(
	'refreshes formulas that read literal target-page names: %s',
	async (name) => {
		const bytes = await fixture({
			pages: [
				{ id: '0', contents: '<Shapes/>', attributes: `NameU="${name}"`, pageCells },
				{
					id: '1',
					contents: `<Shapes>${shape('1', cell('Width', 1, `Pages[${name}]!ThePage!PageWidth`))}</Shapes>`,
				},
			],
		});
		const saved = await editVsdx(bytes, [command]);
		expect(saved.changedParts).toEqual(['visio/pages/page2.xml', 'visio/pages/pages.xml']);
		const page = await (
			await JSZip.loadAsync(saved.bytes)
		)
			.file('visio/pages/page2.xml')!
			.async('string');
		expect(page).toContain(`<Cell N="Width" V="6.25" F="Pages[${name}]!ThePage!PageWidth"/>`);
	},
);
it('refuses a target-page reference whose bracketed name the qualifier reader cannot read', async () => {
	const bytes = await fixture({
		pages: [
			{ id: '0', contents: '<Shapes/>', attributes: 'NameU="[x]"', pageCells },
			{
				id: '1',
				contents: `<Shapes>${shape('1', cell('Width', 1, 'Pages[[x]]!ThePage!PageWidth'))}</Shapes>`,
			},
		],
	});
	await expect(editVsdx(bytes, [command])).rejects.toMatchObject({
		code: 'EDIT_UNSUPPORTED_PAGE_SIZE_DEPENDENCY',
	});
});
it('does not mask case-folded aliases shared by target and independent page names', async () => {
	const bytes = await fixture({
		pages: [
			{ id: '0', contents: '<Shapes/>', attributes: 'NameU="SHARED"', pageCells },
			{
				id: '1',
				contents: `<Shapes>${shape('1', cell('Width', 1, 'Pages[shared]!ThePage!PageWidth'))}</Shapes>`,
				attributes: 'NameU="shared"',
			},
		],
	});
	await expect(editVsdx(bytes, [command])).rejects.toMatchObject({
		code: 'EDIT_UNSUPPORTED_PAGE_SIZE_DEPENDENCY',
	});
});
it.each(['_WALKGLUE(BegTrigger,EndTrigger,WalkPreference)', '_XFTRIGGER(Sheet.1!EventXFMod)'])(
	'refuses native glue formulas outside connected direct shape cells: %s',
	async (formula) => {
		for (const contents of [
			`<Cell N="BeginX" V="0" F="${formula}"/>`,
			`<Shapes>${shape('1', cell('BeginX', 0, formula))}</Shapes>`,
			`<Shapes>${shape('1', `<Section N="User"><Row>${cell('BegTrigger', 0, formula)}</Row></Section>`)}</Shapes><Connects><Connect FromSheet="1" ToSheet="1"/></Connects>`,
		]) {
			const bytes = await fixture({ pages: [{ id: '0', contents, pageCells }] });
			await expect(editVsdx(bytes, [command])).rejects.toMatchObject({
				code: 'EDIT_UNSUPPORTED_PAGE_SIZE_DEPENDENCY',
			});
		}
	},
);
it('leaves literal formula strings independent of page references and unknown function names', async () => {
	const bytes = await fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', '<Section N="User"><Row N="Label"><Cell N="Value" V="literal" U="STR" F="&quot;ThePage!PageWidth UNKNOWNFUNCTION()&quot;"/></Row></Section>')}</Shapes>`,
				pageCells,
			},
		],
	});
	expect((await editVsdx(bytes, [command])).changedParts).toEqual(['visio/pages/pages.xml']);
});
it.each([
	['SETATREF(User.Width)', true],
	['SETF(GetRef(User.A),User.B)+THEMEPROP(&quot;Embellishment&quot;)', true],
	['SETF(&quot;ThePage!PageWidth&quot;,User.B)', false],
	['SETF(&quot;PageWidth&quot;,User.B)', false],
	['SETATREF(ThePage!PageWidth)', false],
	['EVALCELL(User.A)', false],
])('reads the formula %s of a master as it is written', async (formula, sized) => {
	const bytes = await fixture({
		masters: [{ id: '4', shapes: shape('9', cell('Width', 1, formula)) }],
		pages: [{ id: '0', contents: `<Shapes>${shape('1', '', 'Master="4"')}</Shapes>`, pageCells }],
	});
	const saved = editVsdx(bytes, [command]);
	if (sized) expect((await saved).changedParts).toEqual(['visio/pages/pages.xml']);
	else await expect(saved).rejects.toMatchObject({ code: 'EDIT_UNSUPPORTED_PAGE_SIZE_DEPENDENCY' });
});
it('resizes a page that holds a stencil connector with its glue and text formulas', async () => {
	const ends = ['BeginX', 'BeginY', 'EndX', 'EndY'].map((name) =>
		cell(name, 1, '_WALKGLUE(BegTrigger,EndTrigger,WalkPreference)'),
	);
	const text =
		cell('TxtPinX', 1, 'SETATREF(Controls.TextPosition)') +
		cell('XCon', 0, 'IF(OR(STRSAME(SHAPETEXT(TheText),&quot;&quot;),HideText),5,0)');
	const connector = shape(
		'2',
		ends.join('') + cell('BegTrigger', 2, '_XFTRIGGER(Sheet.1!EventXFMod)') + text,
		'Type="Shape" Master="4"',
	);
	const bytes = await fixture({
		masters: [{ id: '4', shapes: shape('9', text, 'Type="Shape"') }],
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1')}${connector}</Shapes><Connects><Connect FromSheet="2" ToSheet="1"/></Connects>`,
				pageCells,
			},
		],
	});
	expect((await editVsdx(bytes, [command])).changedParts).toEqual(['visio/pages/pages.xml']);
});
