import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx, simpleTextBoxDrawing, type InlineImage, type Paragraph } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

async function blank(): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}
const xmlOf = async (bytes: Uint8Array) =>
	(await (await JSZip.loadAsync(bytes)).file('word/document.xml')?.async('string')) ?? '';

/** `zip` read and saved again without an edit. */
const untouched = async (zip: JSZip) =>
	(await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).save();

const newBox = (lines: string[], border = true): InlineImage => ({
	relId: '',
	partName: '',
	contentType: '',
	widthPx: 192,
	heightPx: 96,
	unsupported: 'Text box',
	textBoxText: lines,
	textBoxEditable: true,
	textBoxBorder: border,
});

describe('inserted text boxes', () => {
	it('saves editable WordArt with native text fill and outline and retains them after editing', async () => {
		const loaded = await loadDocx(await blank());
		const wordArt = {
			fill: '1769A5',
			outline: '103D63',
			shadow: '45460D',
			warp: { preset: 'textArchUp', guides: [{ name: 'adj', formula: 'val 10800000' }] },
		};
		const image = { ...newBox(['Sales'], false), textBoxContent: { blocks: [], wordArt } };
		(loaded.model.blocks[0] as Paragraph).runs.push({ text: '', image });
		const saved = await loaded.save();
		const xml = await xmlOf(saved);
		expect(xml).toContain('fromWordArt="1"');
		expect(xml).toContain('w14:textOutline');
		expect(xml).toContain('w14:shadow');
		expect(xml).toContain('prst="textArchUp"');
		expect(xml).toContain('<w:pPr><w:jc w:val="center"/></w:pPr>');
		const normalized = await JSZip.loadAsync(saved);
		normalized.file(
			'word/document.xml',
			xml.replace(/<w14:textFill\b[^>]*>[\s\S]*?<\/w14:textFill>/g, ''),
		);
		const back = await loadDocx(await normalized.generateAsync({ type: 'uint8array' }));
		const shape = (back.model.blocks[0] as Paragraph).runs.find((run) => run.image)?.image;
		expect(shape).toMatchObject({ textBoxEditable: true, textBoxContent: { wordArt } });
		if (!shape) throw new Error('WordArt was lost');
		shape.textBoxText = ['Revenue'];
		if (!shape.textBoxContent) throw new Error('Missing WordArt content');
		shape.textBoxContent.wordArt = {
			fill: 'FFFFFF',
			outline: '222222',
			warp: { preset: 'textWave1', guides: [] },
		};
		const edited = await xmlOf(await back.save());
		expect(edited).toContain('<w:t>Revenue</w:t>');
		expect(edited).toContain('w14:val="222222"');
		expect(edited).toContain('prst="textWave1"');
		expect(edited).not.toContain('prst="textArchUp"');
	});

	it('round-trips a native gradient WordArt text fill', async () => {
		const loaded = await loadDocx(await blank());
		const wordArt = { fill: '1769A5', gradient: { end: 'B7DDF5', angle: 16200000 } };
		const image = { ...newBox(['Gradient'], false), textBoxContent: { blocks: [], wordArt } };
		(loaded.model.blocks[0] as Paragraph).runs.push({ text: '', image });
		const saved = await loaded.save();
		expect(await xmlOf(saved)).toContain('<w14:gradFill');
		const reopened = await loadDocx(saved);
		expect(
			(reopened.model.blocks[0] as Paragraph).runs.find((run) => run.image)?.image,
		).toMatchObject({
			textBoxEditable: true,
			textBoxContent: { wordArt },
		});
	});

	it('takes a multi-stop gradient as WordArt only in the form it writes', async () => {
		const loaded = await loadDocx(await blank());
		const srgb = (value: string) => ({ kind: 'srgb' as const, value, transforms: [] });
		const wordArt = {
			fill: '1769A5',
			outline: '103D63',
			shadow: '45460D',
			gradient: {
				end: 'B7DDF5',
				angle: 5400000,
				stops: [
					{ position: 0, color: srgb('1769A5') },
					{ position: 50000, color: srgb('FFFFFF') },
					{ position: 100000, color: srgb('B7DDF5') },
				],
			},
		};
		const image = { ...newBox(['Art'], false), textBoxContent: { blocks: [], wordArt } };
		(loaded.model.blocks[0] as Paragraph).runs.push({ text: '', image });
		const saved = await loaded.save();
		const read = async (edit: (xml: string) => string) => {
			const zip = await JSZip.loadAsync(saved);
			const xml = edit(await xmlOf(saved));
			zip.file('word/document.xml', xml);
			const back = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
			const box = (back.model.blocks[0] as Paragraph).runs.find((run) => run.image)?.image;
			return { back, xml, style: box?.textBoxContent?.wordArt };
		};
		expect((await read((xml) => xml)).style).toEqual(wordArt);
		const impact = await read((xml) => xml.replaceAll('"Arial"', '"Impact"'));
		expect(impact.style).toBeUndefined();
		expect(await xmlOf(await impact.back.save())).toContain('"Impact"');
		for (const [from, to] of [
			[/<w:sz w:val="60"\/>/g, '<w:sz w:val="88"/>'],
			[/(<w14:textOutline [^>]*w14:w=")12700"/g, '$119050"'],
			[/w14:dist="38100"/g, 'w14:dist="50800"'],
			[
				/<w14:textFill/g,
				'<w14:props3d xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"/><w14:textFill',
			],
			[/<w:jc w:val="center"\/>/g, '<w:jc w:val="left"/>'],
			[/<w:pPr><w:jc w:val="center"\/><\/w:pPr>/g, ''],
		] as const) {
			const other = await read((xml) => xml.replace(from, to));
			expect(other.xml).not.toBe(await xmlOf(saved));
			expect(other.style, String(from)).toBeUndefined();
		}
	});

	it('round-trips a solid theme colour and keeps it when Word leaves it to w:color', async () => {
		const loaded = await loadDocx(await blank());
		const accent = { kind: 'scheme' as const, value: 'accent2', transforms: [] };
		const wordArt = { fill: 'ED7D31', fillColor: accent };
		const image = { ...newBox(['Theme'], false), textBoxContent: { blocks: [], wordArt } };
		(loaded.model.blocks[0] as Paragraph).runs.push({ text: '', image });
		const saved = await loaded.save();
		const xml = await xmlOf(saved);
		expect(xml).toContain('<w14:schemeClr w14:val="accent2"/>');
		expect(xml).toMatch(/<w:color w:val="ED7D31" w:themeColor="accent2"\/>/);
		const read = async (edit: (source: string) => string) => {
			const zip = await JSZip.loadAsync(saved);
			zip.file('word/document.xml', edit(xml));
			const back = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
			const box = (back.model.blocks[0] as Paragraph).runs.find((run) => run.image)!.image!;
			return { back, box, style: box.textBoxContent?.wordArt };
		};
		expect((await read((source) => source)).style).toEqual(wordArt);
		const plain = await read((source) =>
			source.replace(/<w14:textFill\b[^>]*>[\s\S]*?<\/w14:textFill>/, ''),
		);
		expect(plain.style).toEqual(wordArt);
		// Another colour is written; the theme colour is not lost by another edit.
		plain.box.textBoxContent!.wordArt = { ...wordArt, outline: '222222' };
		const outlined = await xmlOf(await plain.back.save());
		expect(outlined).toContain('w:themeColor="accent2"');
		// In another font it is Word's own, and stays as it is.
		const foreign = await read((source) => source.replaceAll('"Arial"', '"Impact"'));
		expect(foreign.style).toBeUndefined();
		expect(await xmlOf(await foreign.back.save())).toContain('w14:val="accent2"');
	});

	it('draws a solid theme colour in the theme of the document', () => {
		const darker = [{ name: 'lumMod', value: '75000' }];
		const wordArt = {
			fill: 'C55A11',
			fillColor: { kind: 'scheme' as const, value: 'accent2', transforms: darker },
		};
		const { textBoxContent } = simpleTextBoxDrawing(['Art'], false, {
			textBoxContent: { blocks: [], wordArt },
		});
		expect(textBoxContent.blocks[0]).toMatchObject({
			align: 'center',
			runs: [{ textFill: { color: { scheme: 'accent2', lumMod: 75000 } } }],
		});
	});

	it('recolours WordArt from Word in its own font, size, outline and paragraph', async () => {
		const loaded = await loadDocx(await blank());
		const image = {
			...newBox(['Banner'], false),
			textBoxContent: { blocks: [], wordArt: { fill: '1769A5', outline: '103D63' } },
		};
		(loaded.model.blocks[0] as Paragraph).runs.push({ text: '', image });
		const saved = await loaded.save();
		const zip = await JSZip.loadAsync(saved);
		const theme =
			'<w14:solidFill><w14:schemeClr w14:val="accent2"/></w14:solidFill><w14:prstDash w14:val="dash"/>';
		const source = (await xmlOf(saved))
			.replaceAll('"Arial"', '"Impact"')
			.replace('<w:sz w:val="60"/>', '<w:i/><w:sz w:val="96"/>')
			.replace(
				/(<w14:textOutline [^>]*w14:w=")12700("[^>]*>)[\s\S]*?(?=<\/w14:textOutline>)/,
				`$119050$2${theme}`,
			)
			.replace(
				'<w:pPr><w:jc w:val="center"/></w:pPr>',
				'<w:pPr><w:pStyle w:val="Banner"/><w:spacing w:after="0"/><w:jc w:val="center"/><w:rPr><w:b/></w:rPr></w:pPr><w:proofErr w:type="spellStart"/>',
			);
		expect(source).toContain('w14:w="19050"');
		zip.file('word/document.xml', source);
		const back = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const box = (back.model.blocks[0] as Paragraph).runs.find((run) => run.image)!.image!;
		expect(box.textBoxEditable).toBe(true);
		expect(box.textBoxContent?.wordArt).toEqual({ fill: '1769A5' });
		const { textBoxText: _lines, ...rest } = box;
		box.textBoxContent = simpleTextBoxDrawing(['Banner'], false, {
			...rest,
			textBoxContent: { ...box.textBoxContent!, wordArt: { fill: 'C00000' } },
		}).textBoxContent;
		// Drawn in the font it had.
		expect(box.textBoxContent.blocks[0]).toMatchObject({
			runs: [{ text: 'Banner', fontFamily: 'Impact', fontSize: 48, color: '#C00000' }],
		});
		const recoloured = await back.save();
		const xml = await xmlOf(recoloured);
		// Nothing but the colour differs.
		const bare = (value: string) => value.replace(/ xmlns:\w+="[^"]*"/g, '');
		expect(bare(xml.replaceAll('C00000', '1769A5'))).toBe(bare(await xmlOf(await untouched(zip))));
		const again = await loadDocx(recoloured);
		const text = (again.model.blocks[0] as Paragraph).runs.find((run) => run.image)!.image!;
		text.textBoxText = ['Sale'];
		const edited = await xmlOf(await again.save());
		expect(edited).toContain('<w:t>Sale</w:t>');
		expect(edited).toContain('<w:pStyle w:val="Banner"/>');
		expect(edited).toContain('"Impact"');
		expect(edited).toContain(theme);
	});

	it('keeps the width of an outline and the place of a shadow that change colour', async () => {
		const loaded = await loadDocx(await blank());
		const wordArt = { fill: '1769A5', outline: '103D63', shadow: '45460D' };
		const image = { ...newBox(['Art'], false), textBoxContent: { blocks: [], wordArt } };
		(loaded.model.blocks[0] as Paragraph).runs.push({ text: '', image });
		const zip = await JSZip.loadAsync(await loaded.save());
		const source = await zip.file('word/document.xml')!.async('string');
		zip.file(
			'word/document.xml',
			source
				.replace(
					'<w14:srgbClr w14:val="103D63"/>',
					'<w14:srgbClr w14:val="103D63"><w14:lumMod w14:val="50000"/></w14:srgbClr>',
				)
				.replace('w14:w="12700"', 'w14:w="19050"')
				.replace('w14:dist="38100"', 'w14:dist="50800"'),
		);
		const back = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const box = (back.model.blocks[0] as Paragraph).runs.find((run) => run.image)!.image!;
		box.textBoxContent!.wordArt = { fill: '1769A5', outline: '222222', shadow: '333333' };
		const recoloured = await back.save();
		const xml = await xmlOf(recoloured);
		expect(xml).toMatch(/w14:w="19050"[\s\S]*w14:val="222222"/);
		// The colour chosen is the one saved, without the change its old one had.
		expect(xml).not.toContain('w14:lumMod');
		expect(xml).toContain('<w14:alpha');
		expect(xml).toMatch(/w14:dist="50800"[\s\S]*w14:val="333333"/);
		const again = await loadDocx(recoloured);
		(again.model.blocks[0] as Paragraph).runs.find(
			(run) => run.image,
		)!.image!.textBoxContent!.wordArt = { fill: '1769A5' };
		const bare = await xmlOf(await again.save());
		expect(bare).not.toContain('w14:textOutline');
		expect(bare).not.toContain('w14:shadow');
	});

	it.each([
		['a list', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'],
		['another alignment', '<w:jc w:val="right"/>'],
		['a tracked paragraph mark', '<w:rPr><w:ins w:id="9" w:author="A"/></w:rPr>'],
	])('does not offer editing for WordArt with %s', async (_what, properties) => {
		const loaded = await loadDocx(await blank());
		const image = {
			...newBox(['Art'], false),
			textBoxContent: { blocks: [], wordArt: { fill: '1769A5' } },
		};
		(loaded.model.blocks[0] as Paragraph).runs.push({ text: '', image });
		const zip = await JSZip.loadAsync(await loaded.save());
		const source = await zip.file('word/document.xml')!.async('string');
		zip.file('word/document.xml', source.replace('<w:jc w:val="center"/>', properties));
		const back = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const box = (back.model.blocks[0] as Paragraph).runs.find((run) => run.image)!.image!;
		expect(box.textBoxContent?.wordArt).toBeDefined();
		expect(box.textBoxEditable).toBeUndefined();
	});

	it('writes an inline wps text box that reads back as an editable box', async () => {
		const loaded = await loadDocx(await blank());
		(loaded.model.blocks[0] as Paragraph).runs.push({
			text: '',
			image: {
				...newBox(['Hello', '', ' padded ']),
				inlineEffectExtentPx: { left: 0, top: 4, right: 2, bottom: -2 },
			},
		});
		const saved = await loaded.save();
		const xml = await xmlOf(saved);
		expect(xml).toContain('<wp:inline');
		expect(xml).toContain('txBox="1"');
		expect(xml).toMatch(/<wp:extent cx="1828800" cy="914400"\/>/);
		expect(xml).toContain('<wp:effectExtent l="0" t="38100" r="19050" b="-19050"');
		expect(xml).toContain('<w:p/>');
		expect(xml).toContain('xml:space="preserve"> padded </w:t>');
		const reopened = await loadDocx(saved);
		const image = (reopened.model.blocks[0] as Paragraph).runs.find((run) => run.image)!.image!;
		expect(image).toMatchObject({
			unsupported: 'Text box',
			textBoxEditable: true,
			textBoxBorder: true,
			widthPx: 192,
			heightPx: 96,
			inlineEffectExtentPx: { left: 0, top: 4, right: 2, bottom: -2 },
		});
		expect(image.textBoxText).toEqual(['Hello', '', ' padded ']);
	});

	it('edits text, size and outline in place and keeps other XML when only other text changes', async () => {
		const first = await loadDocx(await blank());
		(first.model.blocks[0] as Paragraph).runs.push({ text: '', image: newBox(['One']) });
		const saved = await first.save();
		const loaded = await loadDocx(saved);
		const paragraph = loaded.model.blocks[0] as Paragraph;
		paragraph.runs[0]!.text = 'Changed before';
		expect(await xmlOf(await loaded.save())).toContain('<w:t>One</w:t>');
		const box = paragraph.runs.find((run) => run.image)!.image!;
		box.textBoxText = ['Two', 'Lines'];
		box.widthPx = 288;
		box.textBoxBorder = false;
		const xml = await xmlOf(await loaded.save());
		expect(xml).toContain('<w:t>Two</w:t>');
		expect(xml).not.toContain('<w:t>One</w:t>');
		expect(xml).toContain('cx="2743200"');
		expect(xml).toMatch(/<a:ln><a:noFill\/><\/a:ln>/);
		expect(xml.match(/<wp:inline/g)).toHaveLength(1);
	});

	it('does not offer editing for a floating or formatted Word text box', async () => {
		const zip = new JSZip();
		const formatted = `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="952500" cy="476250"/><wp:docPr id="1" name="Text Box 1"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:txbx><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>Styled</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${W}"><w:body><w:p>${formatted}<w:r><w:t>after</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
		);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const paragraph = loaded.model.blocks[0] as Paragraph;
		expect(paragraph.runs[0]!.image!.textBoxEditable).toBeUndefined();
		// Editing the text beside it no longer rejects the paragraph, and the box XML stays as written.
		paragraph.runs[1]!.text = 'later';
		const xml = await xmlOf(await loaded.save());
		expect(xml).toContain('<w:jc w:val="center"/>');
		expect(xml).toContain('later');
	});
});

it('leaves each line of WordArt its own font when another is taken out', async () => {
	const loaded = await loadDocx(await blank());
	const image = {
		...newBox(['Summer', 'Sale'], false),
		textBoxContent: { blocks: [], wordArt: { fill: '1769A5' } },
	};
	(loaded.model.blocks[0] as Paragraph).runs.push({ text: '', image });
	const saved = await loaded.save();
	const zip = await JSZip.loadAsync(saved);
	// Only the first line, whose properties come first.
	const xml = (await xmlOf(saved)).replace(/w:ascii="Arial" w:hAnsi="Arial"/, (fonts) =>
		fonts.replaceAll('Arial', 'Impact'),
	);
	expect(xml).toContain('"Impact"');
	zip.file('word/document.xml', xml);
	const back = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const box = (back.model.blocks[0] as Paragraph).runs.find((run) => run.image)!.image!;
	expect(box.textBoxEditable).toBe(true);
	box.textBoxText = ['Sale'];
	const edited = await xmlOf(await back.save());
	expect(edited).toContain('<w:t>Sale</w:t>');
	expect(edited).not.toContain('"Impact"');
});
