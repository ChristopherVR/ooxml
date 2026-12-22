import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx, type InlineImage, type Paragraph } from './index';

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
			[/(<w14:textOutline w14:w=")12700"/g, '$119050"'],
			[/w14:dist="38100"/g, 'w14:dist="50800"'],
			[/<w14:textFill/g, '<w14:props3d/><w14:textFill'],
			[/<w:jc w:val="center"\/>/g, '<w:jc w:val="left"/>'],
			[/<w:pPr><w:jc w:val="center"\/><\/w:pPr>/g, ''],
		] as const) {
			const other = await read((xml) => xml.replace(from, to));
			expect(other.xml).not.toBe(await xmlOf(saved));
			expect(other.style, String(from)).toBeUndefined();
		}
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
