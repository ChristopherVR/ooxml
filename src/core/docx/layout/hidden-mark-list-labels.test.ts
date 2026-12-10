import { expect, it } from 'vitest';
import { createDocument, createListDefinition, type Paragraph } from '../index';
import { adaptDocumentModel } from './adapter';

const HIDDEN_MARK =
	'<w:pPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:vanish/></w:rPr></w:pPr>';

type Item = (level: number, text: string, hidden?: 'mark' | 'all') => Paragraph[];

function lines(blocks: (item: Item) => Paragraph[]) {
	const model = createDocument();
	const { catalog, numId } = createListDefinition(undefined, [
		{ level: 0, start: 1, numFmt: 'decimal', lvlText: '%1.' },
		{ level: 1, start: 1, numFmt: 'decimal', lvlText: '%1.%2' },
	]);
	model.numberingCatalog = catalog;
	let id = 0;
	model.blocks = blocks((level, text, hidden) => [
		{
			type: 'paragraph',
			id: `p${id++}`,
			...(level >= 0 ? { numbering: { numId, level } } : {}),
			...(hidden ? { sourceParagraphPropertiesXml: HIDDEN_MARK } : {}),
			runs: text ? [{ text, ...(hidden === 'all' ? { vanish: true } : {}) }] : [],
		},
	]);
	return adaptDocumentModel(model).sections[0]!.blocks.map((block) =>
		block.kind === 'paragraph'
			? block.runs
					.filter((run) => !run.hidden)
					.map((run) => (run.marker ? `[${run.text.trimEnd()}]` : run.text))
					.join('')
			: '',
	);
}

it('draws no label for list paragraphs joined to a hidden paragraph mark', () => {
	expect(
		lines((p) => [
			...p(0, 'Title'),
			...p(1, 'Hidden heading', 'all'),
			...p(1, 'Hidden item one', 'all'),
			...p(1, 'Hidden item two', 'all'),
			...p(-1, ''),
			...p(1, 'Next item'),
		]),
	).toEqual(['[1.]Title', '[1.1]', '[1.4]Next item']);
});

it('keeps the label of a run-in heading and drops the one of the paragraph it runs into', () => {
	expect(
		lines((p) => [
			...p(1, 'Heading. ', 'mark'),
			...p(1, 'Body of the item.'),
			...p(1, 'Last item'),
		]),
	).toEqual(['[1.1]Heading. Body of the item.', '[1.3]Last item']);
});
