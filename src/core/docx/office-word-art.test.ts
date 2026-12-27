import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { WordArtText } from '../../drawingml/word-art';
import { loadDocx, saveDocx, type DocumentModel, type Paragraph } from '../index';
import { editOfficeWordArt, officeWordArt } from './office-word-art';

const NS = [
	['w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'],
	['a', 'http://schemas.openxmlformats.org/drawingml/2006/main'],
	['wp', 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'],
	['wps', 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'],
	['w14', 'http://schemas.microsoft.com/office/word/2010/wordml'],
]
	.map(([prefix, uri]) => `xmlns:${prefix}="${uri}"`)
	.join(' ');
const OUTLINE =
	'<w14:textOutline w14:w="12700" w14:cap="rnd" w14:cmpd="dbl" w14:algn="ctr"><w14:solidFill><w14:schemeClr w14:val="accent2"/></w14:solidFill><w14:prstDash w14:val="dash"/><w14:bevel/></w14:textOutline>';
const SHADOW =
	'<w14:shadow w14:blurRad="63500" w14:dist="50800" w14:dir="2700000" w14:sx="90000" w14:sy="90000" w14:kx="0" w14:ky="0" w14:algn="b"><w14:schemeClr w14:val="accent3"/></w14:shadow>';
const stop = (position: number, value: string, inside = '') =>
	`<w14:gs w14:pos="${position}"><w14:srgbClr w14:val="${value}"${inside ? `>${inside}</w14:srgbClr>` : '/>'}</w14:gs>`;
const GRADIENT = `<w14:textFill><w14:gradFill><w14:gsLst>${stop(0, '000082')}${stop(30000, '66008F', '<w14:alpha w14:val="25000"/>')}${stop(100000, 'FF8200')}</w14:gsLst><w14:path w14:path="circle"><w14:fillToRect w14:l="50000" w14:t="50000" w14:r="50000" w14:b="50000"/></w14:path></w14:gradFill></w14:textFill>`;
const run = (text: string, effects: string) =>
	`<w:r><w:rPr><w:b/><w:color w:val="ED7D31" w:themeColor="accent2"/><w:sz w:val="64"/>${effects}<w14:props3d w14:extrusionH="57150"/></w:rPr>${text}</w:r>`;
const letters = (text: string, effects: string) =>
	`<w:p>${run(`<w:t>${text}</w:t>`, effects)}</w:p>`;

async function open(inside: string, body = '<wps:bodyPr rot="0" vert="horz"/>') {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="2540000" cy="762000"/><wp:docPr id="1" name="WordArt 1"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="762000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></wps:spPr><wps:txbx><w:txbxContent>${inside}</w:txbxContent></wps:txbx>${body}</wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p><w:sectPr/></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const holder = (from: DocumentModel) => (from.blocks[0] as Paragraph).runs[0]!;
	const content = () => holder(model).image!.textBoxContent!;
	return {
		model,
		look: () => officeWordArt(content(), model),
		/** Saves with what `change` makes of the WordArt; the box's markup and what is read again. */
		async save(change: (shown: WordArtText) => void) {
			const { text, style } = structuredClone(officeWordArt(content(), model)!);
			const next = { text, style };
			change(next);
			const target = holder(model);
			target.image = {
				...target.image!,
				textBoxContent: editOfficeWordArt(content(), next, model),
			};
			const saved = await saveDocx(model);
			const part = (await JSZip.loadAsync(saved)).file('word/document.xml')!;
			const again = (await loadDocx(saved)).model;
			return {
				next,
				xml: await part.async('string'),
				again: officeWordArt(holder(again).image!.textBoxContent, again),
			};
		},
	};
}

describe('officeWordArt', () => {
	it('shows the letters, their fill, outline and shadow in the colours of the theme', async () => {
		const { look } = await open(letters('Sales', OUTLINE + SHADOW));
		expect(look()).toMatchObject({
			text: 'Sales',
			style: {
				fillColor: { kind: 'scheme', value: 'accent2', transforms: [] },
				outline: expect.any(String),
				shadow: expect.any(String),
			},
			font: { bold: true, italic: false },
			sizePt: 32,
			outlineEmu: 12700,
		});
	});

	it('reads a gradient along a path, its transparency turned to opacity', async () => {
		const { look } = await open(letters('Sales', GRADIENT));
		const { gradient } = look()!.style;
		expect(gradient).toMatchObject({ path: 'circle', focus: [50000, 50000, 50000, 50000] });
		expect(gradient!.stops![1]!.color.transforms).toEqual([{ name: 'alpha', value: '75000' }]);
	});

	it('is not offered for plain text, nor for what is more than letters', async () => {
		expect((await open(letters('Sales', ''))).look()).toBeUndefined();
		const { look } = await open(
			`<w:p>${run('<w:t>Page</w:t>', OUTLINE)}${run('<w:footnoteReference w:id="2"/>', OUTLINE)}</w:p>`,
		);
		expect(look()).toBeUndefined();
	});

	it('leaves the text of a tracked deletion out, and in place', async () => {
		const box = await open(
			`<w:p><w:del w:id="5" w:author="A">${run('<w:delText>Old</w:delText>', OUTLINE)}</w:del>${run('<w:t>New</w:t>', OUTLINE)}</w:p>`,
		);
		expect(box.look()!.text).toBe('New');
		const { xml, again } = await box.save((shown) => (shown.text = 'Newer'));
		expect(again!.text).toBe('Newer');
		expect(xml).toMatch(/<w:delText[^>]*>Old<\/w:delText>/);
	});
});

describe('editOfficeWordArt', () => {
	it('writes a changed text alone', async () => {
		const source = await open(letters('Sales', OUTLINE + SHADOW));
		const same = await source.save(() => {});
		const { xml, again } = await (
			await open(letters('Sales', OUTLINE + SHADOW))
		).save((shown) => (shown.text = 'Annual sales'));
		expect(again!.text).toBe('Annual sales');
		const markup = (from: string) =>
			from.slice(from.indexOf('<w:body>'), from.indexOf('<w:sectPr'));
		expect(markup(xml).replace('Annual sales', 'Sales')).toBe(markup(same.xml));
	});

	it('changes a colour in place, with the dash, the join and the scale around it', async () => {
		const box = await open(letters('Sales', OUTLINE + SHADOW));
		const { xml, again } = await box.save(({ style }) => {
			style.outline = '00FF00';
			style.shadow = '0000FF';
		});
		expect(again!.style).toMatchObject({ outline: '00FF00', shadow: '0000FF' });
		expect(xml).toContain(
			OUTLINE.replace('<w14:schemeClr w14:val="accent2"/>', '<w14:srgbClr w14:val="00FF00"/>'),
		);
		expect(xml).toContain(
			SHADOW.replace('<w14:schemeClr w14:val="accent3"/>', '<w14:srgbClr w14:val="0000FF"/>'),
		);
		expect(xml).toContain('w14:extrusionH="57150"');
	});

	it('moves a stop of a gradient and keeps its path and transparency', async () => {
		const box = await open(letters('Sales', GRADIENT));
		const { xml, again, next } = await box.save(({ style }) => {
			style.gradient!.stops![1]!.position = 60000;
		});
		expect(again!.style.gradient).toEqual(next.style.gradient);
		expect(xml).toContain(GRADIENT.replace('w14:pos="30000"', 'w14:pos="60000"'));
	});

	it('fills with a theme colour, also for applications without the effects', async () => {
		const box = await open(letters('Sales', GRADIENT));
		const { xml } = await box.save(({ style }) => {
			delete style.gradient;
			style.fill = '70AD47';
			style.fillColor = { kind: 'scheme', value: 'accent6', transforms: [] };
		});
		expect(xml).toContain('<w:color w:val="70AD47" w:themeColor="accent6"/>');
		expect(xml).toContain('<w14:solidFill><w14:schemeClr w14:val="accent6"/></w14:solidFill>');
		expect(xml).not.toContain('gradFill');
	});

	it('adds, changes and removes the transform', async () => {
		const bent = await open(letters('Sales', OUTLINE));
		const added = await bent.save(({ style }) => {
			style.warp = { preset: 'textWave1', guides: [] };
		});
		expect(added.xml).toContain('<a:prstTxWarp prst="textWave1">');
		expect(added.again!.style.warp).toEqual({ preset: 'textWave1', guides: [] });
		const flat = await open(
			letters('Sales', OUTLINE),
			'<wps:bodyPr rot="0" wrap="none"><a:prstTxWarp prst="textWave1"><a:avLst/></a:prstTxWarp></wps:bodyPr>',
		);
		const removed = await flat.save(({ style }) => {
			delete style.warp;
		});
		expect(removed.xml).toMatch(/<wps:bodyPr rot="0" wrap="none"\/?>/);
		expect(removed.xml).not.toContain('textWave1');
	});

	it('gives each new line a paragraph like the one it came from', async () => {
		const box = await open(letters('Sales', OUTLINE) + letters('Costs', SHADOW));
		const { again, xml } = await box.save((shown) => (shown.text = 'Sales\nCosts\nProfit'));
		expect(again!.text).toBe('Sales\nCosts\nProfit');
		expect(xml.match(/<w14:textOutline /g)).toHaveLength(1);
		expect(xml.match(/<w14:shadow /g)).toHaveLength(2);
	});
});
