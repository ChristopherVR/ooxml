import { describe, expect, it } from 'vitest';
import {
	createDocument,
	type Block,
	type Comment,
	type DocumentModel,
	type InlineImage,
} from '../model';
import { equationEdited, ownMarkup, withOwnMarkup } from './shared-markup';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const contentXml = `<w:comment xmlns:w="${W}"><w:p><w:r><w:t>Hi</w:t></w:r></w:p></w:comment>`;
const comment = (extra: Partial<Comment> = {}): Comment => ({
	id: '1',
	author: 'Ada',
	text: 'Hi',
	...extra,
});
const model = (comments: Comment[]): DocumentModel => ({ ...createDocument(), comments });
const link = { rId1: { type: 'hyperlink', target: 'https://example.com/' } };

describe('withOwnMarkup', () => {
	it('keeps the markup of the own document, also of a comment deleted since', () => {
		const own = ownMarkup(model([comment({ contentXml, contentRelationships: link })]), model([]));
		const shared = model([
			comment({ contentXml, contentRelationships: structuredClone(link) }),
			comment({ id: '2' }),
		]);
		expect(withOwnMarkup(shared, own)).toBe(shared);
	});

	it.each([
		['other markup', { contentXml: contentXml.replace('Hi', 'Ho') }],
		['known markup with other relationships', { contentXml, contentRelationships: link }],
		['relationships alone', { contentRelationships: link }],
	])('writes the text of a comment with %s', (_name, extra) => {
		const own = ownMarkup(undefined, model([comment({ contentXml })]));
		const shared = model([comment(extra), comment({ id: '2' })]);
		const checked = withOwnMarkup(shared, own);
		expect(checked.comments).toEqual([comment(), comment({ id: '2' })]);
		expect(shared.comments![0]).toEqual(comment(extra));
	});
});

const picture = (extra: Partial<InlineImage> = {}): InlineImage => ({
	relId: 'rId5',
	partName: 'word/media/image1.png',
	contentType: 'image/png',
	widthPx: 10,
	heightPx: 10,
	...extra,
});
const copied = {
	sourceXml: `<w:r xmlns:w="${W}"><w:drawing/></w:r>`,
	sourceRelationships: { rId9: { type: 'image', partName: 'word/media/image1.png' } },
};
const holding = (image: InlineImage): Block => ({
	type: 'paragraph',
	id: 'p1',
	runs: [{ text: 'a' }, { text: '', image }],
});
const table = (block: Block): Block => ({
	type: 'table',
	id: 't1',
	rows: [[{ paragraphs: [], sourceBlocks: [block] }]] as never,
});
const box = (block: Block): Block =>
	holding(picture({ textBoxContent: { blocks: [block] } as never }));

describe('withOwnMarkup for pictures', () => {
	const places: [string, (block: Block) => Partial<DocumentModel>][] = [
		['the text', (block) => ({ blocks: [block] })],
		['a table', (block) => ({ blocks: [table(block)] })],
		['a text box', (block) => ({ blocks: [box(block)] })],
		['a footnote', (block) => ({ footnotes: [{ id: '1', blocks: [block] }] as never })],
		['an endnote', (block) => ({ endnotes: [{ id: '1', blocks: [block] }] as never })],
		[
			'a header',
			(block) => ({ sections: [{ headers: { default: { blocks: [block] } } }] as never }),
		],
	];

	it.each(places)('keeps a drawing of the own document in %s', (_name, place) => {
		const document = { ...createDocument(), ...place(holding(picture(copied))) };
		expect(withOwnMarkup(structuredClone(document), ownMarkup(document))).toEqual(document);
		expect(withOwnMarkup(document, ownMarkup(document))).toBe(document);
	});

	it.each(places)('writes the picture itself for another drawing in %s', (_name, place) => {
		const shared = { ...createDocument(), ...place(holding(picture(copied))) };
		const before = structuredClone(shared);
		expect(withOwnMarkup(shared, ownMarkup())).toEqual({
			...createDocument(),
			...place(holding(picture())),
		});
		expect(shared).toEqual(before);
	});

	it('writes the text of a drawing that its fields do not describe', () => {
		const shape = picture({ ...copied, partName: '', unsupported: 'SmartArt', altText: 'Plan' });
		const shared = { ...createDocument(), blocks: [holding(shape)] };
		expect(withOwnMarkup(shared, ownMarkup()).blocks).toMatchObject([
			{ runs: [{ text: 'a' }, { text: 'Plan' }] },
		]);
	});
});

const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const equation = (inner: string): Block => ({
	type: 'paragraph',
	id: 'p1',
	runs: [
		{ text: 'a' },
		{
			text: '',
			equation: {
				omml: `<m:oMath xmlns:m="${M}" xmlns:w="${W}">${inner}</m:oMath>`,
				display: false,
			},
		},
	],
});
const math = (text: string) => `<m:r><m:t>${text}</m:t></m:r>`;

describe('withOwnMarkup for equations', () => {
	it.each([
		['a formula', math('x')],
		[
			'a tracked change and a bookmark',
			`<w:ins w:id="1" w:author="Ada">${math('x')}</w:ins><w:bookmarkStart w:id="2" w:name="b"/><w:bookmarkEnd w:id="2"/>`,
		],
	])('keeps %s of a co-author', (_name, inner) => {
		const shared = { ...createDocument(), blocks: [equation(inner)] };
		expect(withOwnMarkup(shared, ownMarkup())).toBe(shared);
	});

	const others: [string, string][] = [
		[
			'a field',
			`${math('x')}<m:r><w:instrText> INCLUDETEXT "a.docx" </w:instrText></m:r>${math('y')}`,
		],
		['a link', `<w:hyperlink r:id="rId1">${math('x')}</w:hyperlink>${math('y')}`],
		['a comment reference', `${math('x')}<m:r><w:commentReference w:id="1"/></m:r>${math('y')}`],
	];
	it('writes the whole text of an equation with a prefix that only the document declares', () => {
		const inner = `<w:hyperlink r:id="rId1">${math('a &lt; b')}</w:hyperlink><m:r><m:t/></m:r><m:r><m:t xml:space="preserve"> &#x2260; </m:t></m:r>${math('c')}`;
		const shared = { ...createDocument(), blocks: [equation(inner)] };
		expect(withOwnMarkup(shared, ownMarkup()).blocks).toMatchObject([
			{ runs: [{ text: 'a' }, { text: 'a < b \u2260 c' }] },
		]);
	});
	it.each(others)('writes the text of an equation with %s', (_name, inner) => {
		const shared = { ...createDocument(), blocks: [equation(inner)] };
		expect(withOwnMarkup(shared, ownMarkup()).blocks).toEqual([
			{ type: 'paragraph', id: 'p1', runs: [{ text: 'a' }, { text: 'xy' }] },
		]);
		expect(withOwnMarkup(structuredClone(shared), ownMarkup(shared))).toEqual(shared);
	});

	it.each(others)('keeps an own equation with %s that the user edited', (_name, inner) => {
		const [before, first, last] = [inner, `${math('1')}${inner}`, `${math('2')}${inner}`].map(
			(text) => ({ ...createDocument(), blocks: [equation(text)] }),
		) as [DocumentModel, DocumentModel, DocumentModel];
		const omml = (model: DocumentModel) =>
			(model.blocks[0] as { runs: { equation?: { omml: string } }[] }).runs[1]!.equation!.omml;
		equationEdited(omml(before), omml(first));
		equationEdited(omml(first), omml(last));
		expect(withOwnMarkup(last, ownMarkup(before))).toBe(last);
		expect(withOwnMarkup(last, ownMarkup())).not.toEqual(last);
	});

	it('writes no text for one that is no markup or longer than any formula', () => {
		for (const omml of [1, '<', ' '.repeat(2 ** 20 + 1)]) {
			const run = { text: '', equation: { omml } } as never;
			const blocks: Block[] = [{ type: 'paragraph', id: 'p1', runs: [run] }];
			expect(withOwnMarkup({ ...createDocument(), blocks }, ownMarkup()).blocks).toEqual([
				{ type: 'paragraph', id: 'p1', runs: [{ text: '' }] },
			]);
		}
	});
});

describe('withOwnMarkup for the other fields that are markup', () => {
	const paragraph = (extra: object, run: object = {}): Partial<DocumentModel> => ({
		blocks: [{ type: 'paragraph', id: 'p1', runs: [{ text: 'a', ...run }], ...extra } as Block],
	});
	const acting = `<w:rPr xmlns:w="${W}"><w:fldSimple w:instr="DATE"/></w:rPr>`;
	const plain = `<w:rPr xmlns:w="${W}"><w:b/></w:rPr>`;
	const revision = { id: '1', kind: 'format' };
	const cases: [string, (xml: string) => Partial<DocumentModel>, Partial<DocumentModel>][] = [
		['kept run properties', (xml) => paragraph({}, { sourceRunPropertiesXml: xml }), paragraph({})],
		[
			'kept paragraph properties',
			(xml) => paragraph({ sourceParagraphPropertiesXml: xml }),
			paragraph({}),
		],
		[
			'former run properties',
			(xml) => paragraph({}, { formatRevision: { ...revision, previousRunPropertiesXml: xml } }),
			paragraph(
				{},
				{ formatRevision: { ...revision, previousRunPropertiesXml: `<w:rPr xmlns:w="${W}"/>` } },
			),
		],
		[
			'a fill of a drawing',
			(xml) =>
				paragraph(
					{},
					{ image: picture({ frameFill: { kind: 'solid', sourceXml: xml } as never }) },
				),
			paragraph({}, { image: picture({ frameFill: { kind: 'solid' } as never }) }),
		],
		[
			'one of several elements',
			(xml) =>
				paragraph({}, { image: picture({ textBoxContent: { extraXml: [plain, xml] } as never }) }),
			paragraph({}, { image: picture({ textBoxContent: { extraXml: [plain] } as never }) }),
		],
	];

	it.each(cases)('leaves out %s that would act', (_name, model, expected) => {
		const shared = { ...createDocument(), ...model(acting) };
		expect(withOwnMarkup(shared, ownMarkup())).toEqual({ ...createDocument(), ...expected });
		expect(withOwnMarkup(structuredClone(shared), ownMarkup(shared))).toEqual(shared);
	});

	it.each(cases)('keeps %s that only format', (_name, model) => {
		const shared = { ...createDocument(), ...model(plain) };
		expect(withOwnMarkup(shared, ownMarkup())).toBe(shared);
	});

	it('keeps own markup that rejecting a tracked change moves to another field', () => {
		const vendor = `<w:rPr xmlns:w="${W}"><v:x xmlns:v="urn:vendor"/></w:rPr>`;
		const before = paragraph({}, { formatRevision: { previousRunPropertiesXml: vendor } });
		const after = { ...createDocument(), ...paragraph({}, { restoredRunPropertiesXml: vendor }) };
		expect(withOwnMarkup(after, ownMarkup(before))).toBe(after);
		expect(withOwnMarkup(after, ownMarkup()).blocks).toEqual(paragraph({}).blocks);
	});

	it('reads the extensions and print settings of a chart as markup', () => {
		const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
		const acts = `<c:extLst><c:ext uri="a"><c:x ${R} r:id="rId1"/></c:ext></c:extLst>`;
		const chart = (space: object) => ({
			...createDocument(),
			...paragraph({}, { image: picture({ chart: { chartSpace: space } as never }) }),
		});
		const shared = chart({ extLst: acts, chartExtLst: acts, printSettings: acts, title: {} });
		expect(withOwnMarkup(shared, ownMarkup())).toEqual(chart({ title: {} }));
		expect(withOwnMarkup(shared, ownMarkup(shared))).toBe(shared);
		const formats = chart({ extLst: '<c:extLst><c:ext uri="a"><c:x/></c:ext></c:extLst>' });
		expect(withOwnMarkup(formats, ownMarkup())).toBe(formats);
	});

	it('writes the base text of a phonetic guide with more than text', () => {
		const ruby = { sourceXml: acting, base: 'b', annotation: 'c' };
		const shared = { ...createDocument(), ...paragraph({}, { text: '', ruby }) };
		expect(withOwnMarkup(shared, ownMarkup()).blocks).toEqual(paragraph({}, { text: 'b' }).blocks);
	});

	it('leaves the markup of a content control to its writer', () => {
		const contentControl = { id: '1', kind: 'text', level: 'block', sourceXml: acting };
		const shared = { ...createDocument(), ...paragraph({ contentControl }) };
		expect(withOwnMarkup(shared, ownMarkup())).toBe(shared);
	});

	it('leaves out the data source of a mail merge and a list of sources that is none', () => {
		const mailMerge = { mainDocumentType: 'formLetters', query: 'a', dataSource: { target: 'b' } };
		const packageInformation = { company: 'c', bibliography: { xml: '<a/>' } };
		const shared = { ...createDocument(), mailMerge, packageInformation };
		expect(withOwnMarkup(shared, ownMarkup())).toEqual({
			...createDocument(),
			mailMerge: { mainDocumentType: 'formLetters' },
			packageInformation: { company: 'c' },
		});
		expect(withOwnMarkup(shared, ownMarkup(shared))).toBe(shared);
	});

	it('gives the same result for the same document', () => {
		const own = ownMarkup();
		const shared = { ...createDocument(), ...paragraph({}, { sourceRunPropertiesXml: acting }) };
		expect(withOwnMarkup(shared, own).blocks[0]).toBe(withOwnMarkup({ ...shared }, own).blocks[0]);
	});
});
