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
