import { TEXTURE_IDS, textureDataUrl } from 'ooxml-core/drawingml';
import type { PptxElement, PptxTableCellStyle, PptxTableData } from 'ooxml-core/pptx';
import { describe, expect, it, vi } from 'vitest';

import { applyRibbonGalleryItem, buildRibbonGallery } from './gallery-registry';
import type { RibbonGalleryContext } from './gallery-types';

const THEME: Record<string, string> = {
	dk1: '#000000',
	lt1: '#ffffff',
	dk2: '#44546a',
	lt2: '#e7e6e6',
	tx1: '#000000',
	bg1: '#ffffff',
	tx2: '#44546a',
	bg2: '#e7e6e6',
	accent1: '#4472c4',
	accent2: '#ed7d31',
	accent3: '#a5a5a5',
	accent4: '#ffc000',
	accent5: '#5b9bd5',
	accent6: '#70ad47',
	hlink: '#0563c1',
	folHlink: '#954f72',
};

/** A 2 x 2 table whose first cell carries a gradient fill. */
function table(): PptxElement {
	const rows = [0, 1].map((r) => ({
		height: 20,
		cells: [0, 1].map((c) => ({
			text: `${r}${c}`,
			...(r === 0 &&
				c === 0 && {
					style: {
						fillMode: 'gradient',
						gradientFillStops: [{ color: '#ff0000', position: 0 }],
						gradientFillCss: 'linear-gradient(red, blue)',
						bold: true,
					} satisfies PptxTableCellStyle,
				}),
		})),
	}));
	const data: PptxTableData = { columnWidths: [0.5, 0.5], rows };
	return {
		id: 't1',
		type: 'table',
		x: 0,
		y: 0,
		width: 200,
		height: 40,
		tableData: data,
	} as unknown as PptxElement;
}

function apply(item: string, ctx: RibbonGalleryContext): PptxTableData {
	const result = applyRibbonGalleryItem('tableShading', item, ctx);
	if (result?.kind !== 'element') throw new Error('expected an element result');
	return (result.patch as { tableData: PptxTableData }).tableData;
}

const style = (data: PptxTableData, r: number, c: number): PptxTableCellStyle =>
	data.rows[r]?.cells[c]?.style ?? {};

const ctx = (extra: Partial<RibbonGalleryContext> = {}): RibbonGalleryContext => ({
	element: table(),
	themeColorMap: THEME,
	...extra,
});

describe('Table Design > Shading', () => {
	it('shows the theme grid, the ten Standard Colors and a No Fill command', () => {
		const gallery = buildRibbonGallery('tableShading', ctx());
		expect(gallery.disabled).toBe(false);
		const [theme, standard] = gallery.sections;
		expect(theme?.titleKey).toBe('pptx.colorPicker.themeColors');
		expect(theme?.columns).toBe(10);
		expect(theme?.items).toHaveLength(60);
		expect(theme?.items[0]?.id).toBe('theme-bg1');
		expect(theme?.items[4]).toMatchObject({
			id: 'theme-accent1',
			labelKey: 'pptx.themeColor.accent1',
		});
		expect(theme?.items[14]).toMatchObject({
			id: 'theme-accent1-lighter-80',
			labelKey: 'pptx.themeColor.swatchLighter',
			labelParams: { percent: 80 },
			labelParamKeys: { color: { key: 'pptx.themeColor.accent1', fallback: 'Accent 1' } },
			label: 'Accent 1, Lighter 80%',
		});
		expect(standard?.items.map((item) => item.id)).toStrictEqual([
			'standard-darkRed',
			'standard-red',
			'standard-orange',
			'standard-yellow',
			'standard-lightGreen',
			'standard-green',
			'standard-lightBlue',
			'standard-blue',
			'standard-darkBlue',
			'standard-purple',
		]);
		expect(standard?.items[0]).toMatchObject({
			labelKey: 'pptx.colorPicker.officeStandard.darkRed',
			label: 'Dark Red',
		});
		expect(gallery.footer).toStrictEqual([
			{ id: 'noFill', labelKey: 'pptx.gallery.tableDesign.shading.noFill', label: 'No Fill' },
			{
				id: 'moreColors',
				labelKey: 'pptx.gallery.tableDesign.shading.moreColors',
				label: 'More Fill Colors...',
				input: 'color',
			},
			{
				id: 'eyedropper',
				labelKey: 'pptx.ribbon.eyedropper',
				label: 'Eyedropper',
				input: 'eyedropper',
			},
			{
				id: 'picture',
				labelKey: 'pptx.gallery.tableDesign.shading.picture',
				label: 'Picture...',
				input: 'picture',
				// Four cells share 24 MiB of base64.
				maxBytes: 4.5 * 1024 * 1024 - 64,
			},
			{
				id: 'background-picture',
				labelKey: 'pptx.gallery.tableDesign.shading.backgroundPicture',
				label: 'Table Background Picture...',
				input: 'picture',
				// One copy of the picture, whatever the number of cells.
				maxBytes: 18 * 1024 * 1024 - 64,
			},
			{
				id: 'background-moreColors',
				labelKey: 'pptx.gallery.tableDesign.shading.moreBackground',
				label: 'More Table Background Colors...',
				input: 'color',
			},
			{
				id: 'background-none',
				labelKey: 'pptx.gallery.tableDesign.shading.noBackground',
				label: 'No Table Background',
			},
		]);
		for (const item of [...(theme?.items ?? []), ...(standard?.items ?? [])]) {
			expect(item.previewSvg).toMatch(/fill="#[0-9a-f]{6}"/i);
		}
	});

	it('leaves out the theme grid when the deck has no theme colours', () => {
		const gallery = buildRibbonGallery('tableShading', { element: table() });
		expect(gallery.sections.map((section) => section.id)).toStrictEqual([
			'standard',
			'gradient-light',
			'gradient-dark',
			'textures',
			'background-colours',
		]);
	});

	it('is disabled without a table', () => {
		expect(buildRibbonGallery('tableShading', { element: null }).disabled).toBe(true);
		expect(applyRibbonGalleryItem('tableShading', 'noFill', { element: null })).toBeNull();
		expect(applyRibbonGalleryItem('tableShading', 'standard-pink', ctx())).toBeNull();
	});

	it('fills every cell with a theme step when the table frame is selected', () => {
		const data = apply('theme-accent1-lighter-80', ctx());
		for (const [r, c] of [
			[0, 0],
			[0, 1],
			[1, 0],
			[1, 1],
		] as const) {
			expect(style(data, r, c)).toMatchObject({
				fillMode: 'solid',
				backgroundColorRef: { scheme: 'accent1', lumMod: 0.2, lumOff: 0.8 },
			});
		}
		// The gradient is replaced; the cell's text formatting stays.
		expect(style(data, 0, 0).gradientFillCss).toBeUndefined();
		expect(style(data, 0, 0).gradientFillStops).toBeUndefined();
		expect(style(data, 0, 0).bold).toBe(true);
	});

	it('fills only the selected cells with a standard colour and marks it applied', () => {
		const selectedTableCells = [{ row: 1, column: 1 }];
		const data = apply('standard-darkRed', ctx({ selectedTableCells }));
		expect(style(data, 1, 1)).toStrictEqual({ fillMode: 'solid', backgroundColor: '#c00000' });
		expect(style(data, 1, 0)).toStrictEqual({});

		const element = { ...table(), tableData: data } as PptxElement;
		const gallery = buildRibbonGallery('tableShading', ctx({ element, selectedTableCells }));
		const applied = gallery.sections.flatMap((section) =>
			section.items.filter((item) => item.applied).map((item) => item.id),
		);
		expect(applied).toStrictEqual(['standard-darkRed']);
	});

	it('marks the theme swatch a cell carries', () => {
		const data = apply('theme-accent2-darker-25', ctx());
		const element = { ...table(), tableData: data } as PptxElement;
		const gallery = buildRibbonGallery('tableShading', ctx({ element }));
		const applied = gallery.sections.flatMap((section) =>
			section.items.filter((item) => item.applied).map((item) => item.id),
		);
		expect(applied).toStrictEqual(['theme-accent2-darker-25']);
	});

	it('fills with a light or dark variation that keeps following the theme', () => {
		const solid = {
			...table(),
			tableData: apply('theme-accent1', ctx()),
		} as PptxElement;
		const data = apply('gradient-light-angle:45', ctx({ element: solid }));
		const light = style(data, 1, 1);
		const stopXml = (transform: string, value: number, satMod: number) => ({
			'a:schemeClr': {
				'@_val': 'accent1',
				[transform]: { '@_val': String(value) },
				'a:satMod': { '@_val': String(satMod) },
			},
		});
		// The stops PowerPoint 16 writes for its own Light Variations tiles.
		expect(light).toMatchObject({
			fillMode: 'gradient',
			gradientFillType: 'linear',
			gradientFillAngle: 45,
			gradientFillStops: [
				{ position: 0, originalColorXml: stopXml('a:tint', 66000, 160000) },
				{ position: 50, originalColorXml: stopXml('a:tint', 44500, 160000) },
				{ position: 100, originalColorXml: stopXml('a:tint', 23500, 160000) },
			],
		});
		expect(light.gradientFillCss).toMatch(/^linear-gradient/u);
		expect(light.backgroundColor).toBeUndefined();

		// A second pick starts from the same colour, and the tile in use is marked.
		const element = { ...table(), tableData: data } as PptxElement;
		const applied = buildRibbonGallery('tableShading', ctx({ element }))
			.sections.flatMap((section) => section.items)
			.filter((item) => item.applied);
		expect(applied.map((item) => item.id)).toStrictEqual(['gradient-light-angle:45']);
		const dark = style(apply('gradient-dark-focus:top-left', ctx({ element })), 0, 0);
		expect(dark).toMatchObject({
			gradientFillType: 'radial',
			gradientFillPathType: 'circle',
			gradientFillFillToRect: { l: 0, t: 0, r: 1, b: 1 },
			gradientFillTileRect: { l: -1, t: -1, r: 0, b: 0 },
			gradientFillStops: [
				{ originalColorXml: stopXml('a:shade', 30000, 115000) },
				{ originalColorXml: stopXml('a:shade', 67500, 115000) },
				{ originalColorXml: stopXml('a:shade', 100000, 115000) },
			],
		});
		expect(dark.gradientFillAngle).toBeUndefined();
	});

	it('varies a colour outside the theme without a theme reference', () => {
		const element = { ...table(), tableData: apply('standard-red', ctx()) } as PptxElement;
		const [first] =
			style(apply('gradient-dark-angle:90', ctx({ element })), 0, 0).gradientFillStops ?? [];
		expect(first?.originalColorXml).toStrictEqual({
			'a:srgbClr': {
				'@_val': 'FF0000',
				'a:shade': { '@_val': '30000' },
				'a:satMod': { '@_val': '115000' },
			},
		});
		expect(first?.color).toMatch(/^#[0-9a-f]{6}$/iu);
		expect(first?.color).not.toBe('#ff0000');
	});

	it('No Fill writes an explicit none and drops the old fill', () => {
		const data = apply('noFill', ctx({ selectedTableCells: [{ row: 0, column: 0 }] }));
		expect(style(data, 0, 0)).toStrictEqual({ fillMode: 'none', bold: true });
		expect(style(data, 0, 1)).toStrictEqual({});
	});

	it('applies a More Fill Colors or Eyedropper colour and adds it to Recent Colors', () => {
		const remembered: string[] = [];
		const context = ctx({
			selectedTableCells: [{ row: 1, column: 0 }],
			rememberColor: (hex) => remembered.push(hex),
		});
		const result = applyRibbonGalleryItem('tableShading', 'moreColors', context, '#3A7BD5');
		if (result?.kind !== 'element') throw new Error('expected an element result');
		const data = (result.patch as { tableData: PptxTableData }).tableData;
		expect(style(data, 1, 0)).toStrictEqual({ fillMode: 'solid', backgroundColor: '#3a7bd5' });
		applyRibbonGalleryItem('tableShading', 'eyedropper', context, '#112233');
		expect(remembered).toStrictEqual(['#3a7bd5', '#112233']);
		// Without a colour (the dialog was cancelled) nothing happens.
		expect(applyRibbonGalleryItem('tableShading', 'moreColors', context)).toBeNull();
		expect(applyRibbonGalleryItem('tableShading', 'eyedropper', context, 'red')).toBeNull();
		expect(remembered).toHaveLength(2);
	});

	it('shows the Recent Colors row and fills with a recent colour', () => {
		const context = ctx({ recentColors: ['#3A7BD5', 'nope', '#3a7bd5', '#00FF00'] });
		const recent = buildRibbonGallery('tableShading', context).sections.find(
			(section) => section.id === 'recent',
		);
		expect(recent?.titleKey).toBe('pptx.colorPicker.recentColors');
		expect(recent?.items.map((item) => item.id)).toStrictEqual(['recent-3a7bd5', 'recent-00ff00']);
		expect(recent?.items[0]).toMatchObject({
			labelKey: 'pptx.colorPicker.recentColor',
			labelParams: { hex: '#3A7BD5' },
		});
		const data = apply('recent-00ff00', {
			...context,
			selectedTableCells: [{ row: 0, column: 1 }],
		});
		expect(style(data, 0, 1)).toStrictEqual({ fillMode: 'solid', backgroundColor: '#00ff00' });
		expect(applyRibbonGalleryItem('tableShading', 'recent-123456', context)).toBeNull();
		expect(
			buildRibbonGallery('tableShading', ctx()).sections.some((section) => section.id === 'recent'),
		).toBe(false);
	});

	it('starts More Fill Colors at the colour the cell carries', () => {
		const data = apply('standard-blue', ctx());
		const element = { ...table(), tableData: data } as PptxElement;
		const more = buildRibbonGallery('tableShading', ctx({ element })).footer?.find(
			(action) => action.id === 'moreColors',
		);
		expect(more?.value).toBe('#0070c0');
	});
});

describe('Table Design > Shading > Picture', () => {
	const PNG = 'data:image/png;base64,iVBORw0KGgo=';
	const pick = (action: string | undefined, context = ctx()) =>
		applyRibbonGalleryItem('tableShading', 'picture', context, action);

	it('fills the selected cells with the picture and drops their old fill', () => {
		const result = pick(PNG, ctx({ selectedTableCells: [{ row: 0, column: 0 }] }));
		if (result?.kind !== 'element') throw new Error('expected an element result');
		const data = (result.patch as { tableData: PptxTableData }).tableData;
		expect(style(data, 0, 0)).toStrictEqual({
			bold: true,
			fillMode: 'image',
			backgroundImageFillData: PNG,
		});
		expect(style(data, 0, 1)).toStrictEqual({});
	});

	it.each([
		undefined,
		'https://example.test/a.png',
		'data:image/svg+xml;base64,PHN2Zy8+',
		'data:text/html;base64,PGI+',
		'data:image/png,x',
	])('ignores %s', (action) => {
		expect(pick(action)).toBeNull();
	});

	it('takes a smaller file the more cells it fills', () => {
		const limit = (extra: Partial<RibbonGalleryContext>) =>
			buildRibbonGallery('tableShading', ctx(extra)).footer?.find(
				(action) => action.id === 'picture',
			)?.maxBytes ?? 0;
		const one = limit({ selectedTableCells: [{ row: 0, column: 0 }] });
		expect(one).toBe(18 * 1024 * 1024 - 64);
		expect(limit({})).toBeLessThan(one / 3);
	});
});

describe('Table Design > Shading > Texture', () => {
	it('tiles a texture of our own over the selected cells and marks it', () => {
		const data = apply('texture-wood', ctx({ selectedTableCells: [{ row: 0, column: 0 }] }));
		expect(style(data, 0, 0)).toMatchObject({
			fillMode: 'image',
			backgroundImageFillData: textureDataUrl('wood'),
			backgroundImageFillTile: { tileScaleX: 1, tileScaleY: 1, tileAlignment: 'tl' },
		});
		expect(style(data, 0, 0).gradientFillStops).toBeUndefined();
		expect(style(data, 0, 1)).toStrictEqual({});
		const element = { ...table(), tableData: data } as PptxElement;
		const section = buildRibbonGallery('tableShading', ctx({ element })).sections.find(
			({ id }) => id === 'textures',
		);
		expect(section?.items.filter((item) => item.applied).map((item) => item.id)).toStrictEqual([
			'texture-wood',
		]);
		expect(section?.items).toHaveLength(TEXTURE_IDS.length);
	});

	it('is replaced whole by a colour', () => {
		const element = { ...table(), tableData: apply('texture-sand', ctx()) } as PptxElement;
		const data = apply('standard-red', ctx({ element }));
		expect(style(data, 0, 0).backgroundImageFillTile).toBeUndefined();
		expect(style(data, 0, 0).backgroundImageFillData).toBeUndefined();
	});
});

describe('Table Design > Shading > Table Background', () => {
	it('fills the table itself and leaves the cells alone', () => {
		const before = (table() as { tableData?: PptxTableData }).tableData!;
		const data = apply('background-theme-accent2', ctx());
		expect(data.tableFill).toStrictEqual({ schemeColor: 'accent2' });
		expect(data.rows).toStrictEqual(before.rows);
		expect(apply('background-standard-red', ctx()).tableFill).toStrictEqual({
			schemeColor: '',
			color: '#ff0000',
		});
		expect(apply('background-none', ctx()).tableFill).toStrictEqual({
			schemeColor: '',
			noFill: true,
		});
	});

	it('takes a colour of the user, and only a colour', () => {
		const rememberColor = vi.fn();
		const pick = (action?: string) =>
			applyRibbonGalleryItem(
				'tableShading',
				'background-moreColors',
				ctx({ rememberColor }),
				action,
			);
		expect(pick('#3A7BD5')).toMatchObject({
			patch: { tableData: { tableFill: { schemeColor: '', color: '#3a7bd5' } } },
		});
		expect(rememberColor).toHaveBeenCalledExactlyOnceWith('#3a7bd5');
		expect(pick()).toBeNull();
		expect(pick('url(x)')).toBeNull();
	});

	it('offers the lighter and darker steps and keeps a pick as the theme colour', () => {
		expect(apply('background-theme-accent2-lighter-80', ctx()).tableFill).toStrictEqual({
			schemeColor: 'accent2',
			lumMod: 20_000,
			lumOff: 80_000,
		});
		expect(apply('background-theme-accent2-darker-25', ctx()).tableFill).toStrictEqual({
			schemeColor: 'accent2',
			lumMod: 75_000,
		});
		const section = buildRibbonGallery('tableShading', ctx()).sections.find(
			({ id }) => id === 'background-colours',
		);
		// Ten theme colours over five steps, and the ten Standard Colors.
		expect(section?.items).toHaveLength(70);
		expect(section?.columns).toBe(10);
	});

	it('takes a picture of the whole table', () => {
		const PNG = 'data:image/png;base64,iVBORw0KGgo=';
		const result = applyRibbonGalleryItem('tableShading', 'background-picture', ctx(), PNG);
		expect(result).toMatchObject({
			patch: { tableData: { tableFill: { schemeColor: '', image: { data: PNG } } } },
		});
		expect(
			applyRibbonGalleryItem('tableShading', 'background-picture', ctx(), 'https://a.test/b.png'),
		).toBeNull();
	});

	it('marks the colour the table has', () => {
		const applied = (item: string) => {
			const element = { ...table(), tableData: apply(item, ctx()) } as PptxElement;
			return buildRibbonGallery('tableShading', ctx({ element }))
				.sections.find((section) => section.id === 'background-colours')
				?.items.filter((entry) => entry.applied)
				.map((entry) => entry.id);
		};
		expect(applied('background-theme-accent2')).toStrictEqual(['background-theme-accent2']);
		expect(applied('background-theme-accent2-lighter-80')).toStrictEqual([
			'background-theme-accent2-lighter-80',
		]);
		expect(applied('background-standard-red')).toStrictEqual(['background-standard-red']);
		expect(applied('background-none')).toStrictEqual([]);
	});
});
