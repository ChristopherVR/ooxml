import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

// The reporter's .docx files for #394 and #397 are not attached to the issues, so the documents
// are generated here with the issues' properties. Word 16.0.20625 measurements, from the issues:
// a default-position superscript leaves the line pitch of 12 pt text unchanged (#394); a 14 pt
// run with `w14:shadow` lowers its baseline and the next line by the extra room of the shadow
// (#397: blurRad 50800 and dist 38100 at 45 degrees give 0.72 and 2.76 pt).
const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const w14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const rels = 'http://schemas.openxmlformats.org/package/2006/relationships';
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

// Arial-like metrics: ascent 0.905 em and descent 0.212 em.
const measurer: TextMeasurer = {
	widthOf: (text, font) => text.length * font.sizePx * 0.5,
	lineHeightOf: (font) => font.sizePx * 1.117,
	ascentOf: (font) => font.sizePx * 0.905,
};

async function laidOutPage(body: string, textMeasurer = measurer) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		`<Relationships xmlns="${rels}"><Relationship Id="rId1" Type="${office}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}" xmlns:w14="${w14}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return layoutDocumentModel(model, textMeasurer).pages[0];
}

async function baselines(body: string, textMeasurer = measurer): Promise<number[]> {
	const page = await laidOutPage(body, textMeasurer);
	return (page?.columns ?? []).flatMap((column) =>
		column.blocks.flatMap((block) =>
			block.kind === 'paragraph'
				? block.lines.map((line) => (block.yPx + line.yPx + (line.baselinePx ?? 0)) * 0.75)
				: [],
		),
	);
}

const fonts = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>';
const spacing =
	'<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>';
const line = (text: string, props: string, tail = '') =>
	`<w:p>${spacing}<w:r><w:rPr>${fonts}${props}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>${tail}</w:p>`;
const pitches = (values: number[]) => values.slice(1).map((value, i) => value - (values[i] ?? 0));

it('does not make a line taller for a default-position superscript (#394)', async () => {
	const sup = (props: string) =>
		Array.from(
			{ length: 5 },
			() =>
				`<w:p>${spacing}<w:r><w:rPr>${fonts}<w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">from the 10</w:t></w:r><w:r><w:rPr>${fonts}<w:sz w:val="24"/>${props}</w:rPr><w:t>th</w:t></w:r><w:r><w:rPr>${fonts}<w:sz w:val="24"/></w:rPr><w:t xml:space="preserve"> hour</w:t></w:r></w:p>`,
		).join('');
	const control = pitches(await baselines(sup('')));
	const superscript = pitches(await baselines(sup('<w:vertAlign w:val="superscript"/>')));
	expect(control).toHaveLength(4);
	for (const [i, value] of superscript.entries())
		expect(Math.abs(value - (control[i] ?? NaN))).toBeLessThan(0.01);
});

async function shadowSteps(blurRad: number, dist: number, halfPoints = 28, dir = 2700000) {
	const effect = `<w14:shadow w14:blurRad="${blurRad}" w14:dist="${dist}" w14:dir="${dir}" w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl"><w14:srgbClr w14:val="000000"><w14:alpha w14:val="60000"/></w14:srgbClr></w14:shadow>`;
	const body = (props: string) =>
		line('Title', `<w:b/><w:sz w:val="${halfPoints}"/>${props}`) +
		line('Next', '<w:sz w:val="22"/>');
	const [plainTitle = 0, plainNext = 0] = await baselines(body(''));
	const [title = 0, next = 0] = await baselines(body(effect));
	return { title: title - plainTitle, next: next - plainNext };
}

it('adds the room of a w14:shadow to the line height, as Word does (#397)', async () => {
	// Word: baseline +0.72 pt and next line +2.76 pt for blurRad 50800 and dist 38100.
	const both = await shadowSteps(50800, 38100);
	expect(Math.abs(both.title - 0.72)).toBeLessThan(0.15);
	expect(Math.abs(both.next - 2.76)).toBeLessThan(0.15);
	// Word: blurRad 101600 alone moves the baseline 2.64 pt and the next line 5.52 pt.
	const blur = await shadowSteps(101600, 0);
	expect(Math.abs(blur.title - 2.64)).toBeLessThan(0.15);
	expect(Math.abs(blur.next - 5.52)).toBeLessThan(0.15);
	// Word: dist 76200 alone leaves the baseline and moves the next line 1.44 pt.
	const offset = await shadowSteps(0, 76200);
	expect(Math.abs(offset.title)).toBeLessThan(0.15);
	expect(Math.abs(offset.next - 1.44)).toBeLessThan(0.15);
	expect(await shadowSteps(0, 0)).toEqual({ title: 0, next: 0 });
});

it('scales the room of a w14:shadow with the size of its run (R-effets-taille)', async () => {
	// Word 16, Arial at 11, 22 and 44 pt: a 3 pt blur adds 0.84, 1.32 and about 2.2 pt above the
	// text and as much below; a 12 pt blur 3.39, 5.28 and 8.55 pt above.
	for (const [halfPoints, blur3, blur12] of [
		[22, 0.84, 3.39],
		[44, 1.32, 5.28],
		[88, 2.18, 8.55],
	] as const) {
		const small = await shadowSteps(38100, 0, halfPoints);
		expect(Math.abs(small.title - blur3)).toBeLessThan(0.15);
		expect(Math.abs(small.next - 2 * blur3)).toBeLessThan(0.3);
		const large = await shadowSteps(152400, 0, halfPoints);
		expect(Math.abs(large.title - blur12)).toBeLessThan(0.15);
	}
	// 2159: a 3 pt blur offset 1.5 pt at 45 degrees on 22 pt text, 0.84 pt above and 1.78 below.
	const sorbonne = await shadowSteps(38100, 19050, 44);
	expect(Math.abs(sorbonne.title - 0.84)).toBeLessThan(0.15);
	expect(Math.abs(sorbonne.next - 2.62)).toBeLessThan(0.15);
});

it('makes a line taller for the w14:shadow of a paragraph mark that supplies it (2159)', async () => {
	// 2159 heads its first page with paragraphs holding only a tab and a shadowed 22 pt mark at
	// 1.5 lines: Word lowers what follows by about 3.9 pt for each of them.
	const shadow =
		'<w14:shadow w14:blurRad="38100" w14:dist="19050" w14:dir="2700000" w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl"><w14:srgbClr w14:val="000000"><w14:alpha w14:val="60000"/></w14:srgbClr></w14:shadow>';
	const body = (effect: string) =>
		`<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="360" w:lineRule="auto"/><w:rPr>${fonts}<w:sz w:val="44"/>${effect}</w:rPr></w:pPr><w:r><w:tab/></w:r></w:p>` +
		line('Next', '<w:sz w:val="22"/>');
	const [, plain = 0] = await baselines(body(''));
	const [, shadowed = 0] = await baselines(body(shadow));
	expect(Math.abs(shadowed - plain - 3.93)).toBeLessThan(0.15);
});

it('adds the room of a w14:glow to the line height (R-effets-taille)', async () => {
	// Word 16: a 5 pt glow on 22 pt Arial adds 1.68 pt above the text and 1.54 below; 10 pt on
	// 11 pt text 2.16 and 2.04.
	const glowSteps = async (rad: number, halfPoints: number) => {
		const effect = `<w14:glow w14:rad="${rad}"><w14:schemeClr w14:val="accent1"><w14:alpha w14:val="60000"/></w14:schemeClr></w14:glow>`;
		const body = (props: string) =>
			line('Title', `<w:sz w:val="${halfPoints}"/>${props}`) + line('Next', '<w:sz w:val="22"/>');
		const [plainTitle = 0, plainNext = 0] = await baselines(body(''));
		const [title = 0, next = 0] = await baselines(body(effect));
		return { title: title - plainTitle, next: next - plainNext };
	};
	const large = await glowSteps(63500, 44);
	expect(Math.abs(large.title - 1.68)).toBeLessThan(0.15);
	expect(Math.abs(large.next - 3.22)).toBeLessThan(0.2);
	const small = await glowSteps(127000, 22);
	expect(Math.abs(small.title - 2.16)).toBeLessThan(0.15);
	expect(Math.abs(small.next - 4.2)).toBeLessThan(0.2);
});

it('adds the room of a w14:reflection below the line (R-reflet)', async () => {
	// Arial with Word's line: 0.938 em above the baseline (ascent and leading), 0.212 below. Word 16
	// at 22 pt lowers the next line by 2.62 pt for a reflection ending at 35 %, 14.02 at 90 %, 16.06
	// at 100 %, nothing at 20 %; 4.78 at 90 % scaled to half; 5.04 more for a 4 pt distance.
	const word: TextMeasurer = {
		widthOf: (text, font) => text.length * font.sizePx * 0.5,
		lineHeightOf: (font) => font.sizePx * 1.15,
		ascentOf: (font) => font.sizePx * 0.938,
	};
	const reflection = (endPos: number, sy = -100000, dist = 0) =>
		`<w14:reflection w14:blurRad="6350" w14:stA="52000" w14:stPos="0" w14:endA="300" w14:endPos="${endPos}" w14:dist="${dist}" w14:dir="5400000" w14:fadeDir="5400000" w14:sx="100000" w14:sy="${sy}" w14:kx="0" w14:ky="0" w14:algn="bl"/>`;
	const drop = async (effect: string) => {
		const body = (props: string) =>
			line('Title', `<w:sz w:val="44"/>${props}`) + line('Next', '<w:sz w:val="22"/>');
		const [plainTitle = 0, plainNext = 0] = await baselines(body(''), word);
		const [title = 0, next = 0] = await baselines(body(effect), word);
		expect(Math.abs(title - plainTitle)).toBeLessThan(0.01);
		return next - plainNext;
	};
	expect(Math.abs((await drop(reflection(35000))) - 2.62)).toBeLessThan(0.2);
	expect(Math.abs((await drop(reflection(90000))) - 14.02)).toBeLessThan(0.2);
	expect(Math.abs((await drop(reflection(100000))) - 16.06)).toBeLessThan(0.2);
	expect(await drop(reflection(20000))).toBeCloseTo(0, 5);
	expect(Math.abs((await drop(reflection(90000, -50000))) - 4.78)).toBeLessThan(0.2);
	expect(Math.abs((await drop(reflection(35000, -100000, 50800))) - 7.66)).toBeLessThan(0.2);
});

it('leaves line spacing alone for a large SYMBOL with the keep-spacing switch', async () => {
	// Word 16, Arial 11 pt: the next paragraph starts 55 pt below a 48 pt SYMBOL without
	// the switch, and 12.5 pt below with it. Both lines occupy the same 44 pt of width.
	const bodyFont = '<w:sz w:val="22"/>';
	const symbolLine = (size: number, keepSpacing: boolean, alone: boolean) =>
		line(
			alone ? '' : 'x',
			bodyFont,
			`<w:r><w:fldChar w:fldCharType="begin"/></w:r>
			<w:r><w:instrText> SYMBOL 65 \\f Arial \\s ${size}${keepSpacing ? ' \\h' : ''} </w:instrText></w:r>
			<w:r><w:fldChar w:fldCharType="end"/></w:r>
			${alone ? '' : `<w:r><w:rPr>${fonts}${bodyFont}</w:rPr><w:t>Z</w:t></w:r>`}`,
		) + line('next', bodyFont);
	const metrics = async (size: number, keepSpacing = false, alone = false) => {
		const page = await laidOutPage(symbolLine(size, keepSpacing, alone));
		const [first, following] = page?.columns[0]?.blocks ?? [];
		if (first?.kind !== 'paragraph' || following?.kind !== 'paragraph')
			throw new Error('Expected two laid-out paragraphs.');
		return {
			pitch: following.yPx - first.yPx,
			glyph: first.lines[0]?.fragments.find((fragment) => fragment.text === 'A'),
		};
	};
	const large = await metrics(48);
	const largeFixed = await metrics(48, true);
	const small = await metrics(11, true);
	expect(large.pitch).toBeGreaterThan(small.pitch * 4);
	expect(largeFixed.pitch).toBeCloseTo(small.pitch, 5);
	expect(largeFixed.glyph).toMatchObject({
		fontSizePt: 48,
		widthPx: large.glyph?.widthPx,
	});
	expect(largeFixed.glyph!.widthPx).toBeGreaterThan(small.glyph!.widthPx * 4);

	// Word also keeps the paragraph mark's spacing when the symbol is alone on the line.
	const largeAlone = await metrics(48, true, true);
	const smallAlone = await metrics(11, true, true);
	expect(largeAlone.pitch).toBeCloseTo(smallAlone.pitch, 5);
	expect(largeAlone.glyph).toMatchObject({ fontSizePt: 48, widthPx: large.glyph?.widthPx });
});
