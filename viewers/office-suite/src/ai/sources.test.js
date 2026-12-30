import assert from 'node:assert/strict';
import test from 'node:test';
import { withoutSources } from './markdown.js';
import { toShared } from './shared.js';
import { cellsIn, collectSources } from './sources.js';

const files = [
	{
		id: 'book',
		name: 'Budget.xlsx',
		kind: 'xlsx',
		revision: 4,
		content: { sheets: [{ index: 1, name: 'Costs', cells: [{ address: 'B7', value: 12 }] }] },
	},
	{
		id: 'doc',
		name: 'Brief.docx',
		kind: 'docx',
		revision: 1,
		content: { paragraphs: [{ id: 't5-r0c0p1', runs: [] }] },
	},
	{
		id: 'deck',
		name: 'Review.pptx',
		kind: 'pptx',
		revision: 2,
		content: { slides: [{ index: 2, elements: [{ id: 'ppt/slides/slide3.xml-shape-0' }] }] },
	},
	{
		id: 'flow',
		name: 'Flow.vsdx',
		kind: 'vsdx',
		revision: 3,
		content: {
			pages: [{ id: '0', name: 'Page-1', shapes: [{ id: '1', children: [{ id: '9' }] }] }],
		},
	},
];
const sources = (text) => collectSources(text, files);

test('a citation opens the cells, passage, slide object or grouped shape it names', () => {
	const found = sources(
		'[B7](source:book/1!B7) [rows](source:book/1!A7:c9) [scope](source:doc/t5-r0c0p1) [slide 3](source:deck/2) [title](source:deck/2/ppt%2Fslides%2Fslide3.xml-shape-0) [Approve](source:flow/0/9)',
	);
	assert.deepEqual(found['source:book/1!B7'], {
		id: 'book',
		revision: 4,
		target: { type: 'cells', sheetIndex: 1, cells: [{ address: 'B7' }] },
		title: 'Open Budget.xlsx at Costs!B7',
	});
	assert.deepEqual(found['source:book/1!A7:c9'].target.cells, [{ address: 'A7:C9' }]);
	assert.equal(found['source:doc/t5-r0c0p1'].target.paragraphId, 't5-r0c0p1');
	assert.deepEqual(found['source:deck/2'].target, { type: 'slide', slideIndex: 2 });
	assert.equal(
		found['source:deck/2/ppt%2Fslides%2Fslide3.xml-shape-0'].target.elementId,
		'ppt/slides/slide3.xml-shape-0',
	);
	assert.deepEqual(found['source:flow/0/9'].target, {
		type: 'shape_text',
		pageId: '0',
		shapeId: '9',
	});
});

test('a place the request did not read is never a link', () => {
	const invented = [
		'source:book/1!B8',
		'source:book/0!B7',
		'source:book/1!B7;DROP',
		'source:doc/p99',
		'source:deck/0',
		'source:deck/2/other',
		'source:flow/0/8',
		'source:gone/1!B7',
		'source:book',
		'source:doc/%E0%A4%A',
	];
	assert.deepEqual(sources(invented.map((href) => `[x](${href})`).join(' ')), {});
});

test('A1 areas include whole columns, whole rows and several ranges', () => {
	const inside = (ref, address) => cellsIn(ref)(address);
	assert.ok(inside('C5:B2', 'B4'));
	assert.ok(!inside('B2:C5', 'D4'));
	assert.ok(inside('A:B', 'B900'));
	assert.ok(inside('3:5', 'XFD4'));
	assert.ok(inside('A1,AA10:AB12', 'AB11'));
	assert.ok(!inside('Sheet1!A1', 'A1'));
	assert.ok(!inside('', 'A1'));
});

test('file ids in citations and the selected text do not reach a shared chat or the clipboard', () => {
	const content = 'Costs rise ([Costs!B7](source:book/1!B7)), see [site](https://example.com).';
	const plain = 'Costs rise (Costs!B7), see [site](https://example.com).';
	assert.equal(withoutSources(content), plain);
	const shared = toShared({
		id: 'm',
		role: 'user',
		content,
		selection: { id: 'book', text: 'secret' },
		about: { name: '“secret”', kind: 'docx' },
		sources: sources(content),
	});
	assert.equal(shared.content, plain);
	assert.doesNotMatch(JSON.stringify(shared), /source:|book|secret/u);
});
