import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { CommentBlock, CommentPicture } from './comment-content-model';
import { shownCommentContent } from './comment-paragraphs';
import { loadDocx } from './parse';
import { commentDocx, commentText } from './test-support/comment-content-fixture';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const drawing = (uri: string, content: string, docPr = 'name="Object"') =>
	`<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1905000" cy="952500"/><wp:docPr id="1" ${docPr}/><a:graphic xmlns:a="${A}"><a:graphicData uri="${uri}">${content}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const SHAPE = (docPr?: string) =>
	drawing(
		WPS,
		`<wps:wsp xmlns:wps="${WPS}"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="AA3311"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp>`,
		docPr,
	);
const CHART = drawing(C, `<c:chart xmlns:c="${C}" r:id="rId5"/>`);
const CHART_PART = `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`;

async function chartComment(part?: string): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(await commentDocx(`<w:p>${commentText('See ')}${CHART}</w:p>`));
	const path = 'word/_rels/comments.xml.rels';
	const rels = await zip.file(path)!.async('string');
	zip.file(
		path,
		rels.replace(
			'</Relationships>',
			`<Relationship Id="rId5" Type="${R}/chart" Target="charts/chart1.xml"/></Relationships>`,
		),
	);
	if (part) zip.file('word/charts/chart1.xml', part);
	return zip.generateAsync({ type: 'uint8array' });
}
const pictures = (blocks: readonly CommentBlock[]): CommentPicture[] =>
	blocks.flatMap((block) =>
		block.kind === 'paragraph'
			? block.items.flatMap((item) => ('picture' in item ? [item.picture] : []))
			: [],
	);
const shown = async (bytes: Uint8Array) => {
	const { model } = await loadDocx(bytes);
	return pictures(shownCommentContent(model.comments![0]!, model.commentContent!['0'])!);
};

describe('the objects of a comment', () => {
	it('draws a shape in its colour and at its size', async () => {
		const [picture] = await shown(
			await commentDocx(`<w:p>${commentText('See ')}${SHAPE('name="Oval 1"')}</w:p>`),
		);
		expect(picture).toMatchObject({ widthPx: 200, heightPx: 100, altText: 'Oval 1' });
		expect(picture!.svg).toMatch(/^<svg[^>]*xmlns="http:\/\/www\.w3\.org\/2000\/svg"/);
		expect(picture!.svg!.toUpperCase()).toContain('#AA3311');
	});

	it('keeps the description its author gave it', async () => {
		const [picture] = await shown(
			await commentDocx(`<w:p>${commentText('x')}${SHAPE('name="Oval 1" descr="A sun"')}</w:p>`),
		);
		expect(picture!.altText).toBe('A sun');
	});

	it('draws a chart from its part, and names one whose part is missing', async () => {
		const [drawn] = await shown(await chartComment(CHART_PART));
		expect(drawn!.svg).toContain('<svg');
		expect(drawn!.altText).toBeTruthy();
		const [named] = await shown(await chartComment());
		expect(named!.svg).toBeUndefined();
		expect(named!.altText).toContain('Chart');
	});

	it('draws only so many, and names the rest', async () => {
		const all = await shown(
			await commentDocx(`<w:p>${commentText('x')}${SHAPE().repeat(203)}</w:p>`),
		);
		expect(all).toHaveLength(203);
		expect(all.filter(({ svg }) => svg)).toHaveLength(200);
	});
});

it('takes no drawing of another kind from a co-author', () => {
	const picture = { widthPx: 1, heightPx: 1, svg: { toString: 'x' } };
	const blocks = [{ kind: 'paragraph', items: [{ picture }] }] as unknown as CommentBlock[];
	expect(shownCommentContent({ id: '0', author: 'A', text: '' }, blocks)).toBeUndefined();
});
