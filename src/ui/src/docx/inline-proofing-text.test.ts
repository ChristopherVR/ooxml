import { createDocument } from 'ooxml-core/docx';
import { expect, it } from 'vitest';
import { ProofingParagraphs, proofingParagraph } from './inline-proofing-text';
import { schema } from './schema';

const text = (value: string, mark?: string, attrs?: object) =>
	schema.text(value, mark ? [schema.marks[mark]!.create(attrs)] : []);
const model = createDocument();

it('reads the text with its language, and leaves out what Word does not check', () => {
	const node = schema.nodes.paragraph!.create({ id: 'p' }, [
		text('one '),
		text('deux ', 'language', { language: 'fr-FR' }),
		text('gone ', 'deletion'),
		text('code', 'runProperties', { props: { noProof: true } }),
		schema.nodes.hardBreak!.create(),
		text('日本', 'language', { language: 'en-US', eastAsiaLanguage: 'ja-JP' }),
	]);
	const { stretches } = proofingParagraph(node, 'body:p', model);
	expect(stretches.map(({ text: value, at, skip }) => [value, at, Boolean(skip)])).toEqual([
		['one ', 0, false],
		['deux ', 4, false],
		['code', 14, true],
		['', 18, true],
		['日本', 19, false],
	]);
	expect(stretches[1]!.language).toBe('fr-FR');
	expect(stretches[4]!.language).toBe('ja-JP');
});

it('takes Do not check and the language from the paragraph style', () => {
	const node = schema.nodes.paragraph!.create({ id: 'p', style: 'Code' }, [text('int x')]);
	const { stretches } = proofingParagraph(node, 'body:p', {
		paragraphStyles: {
			docDefaults: {},
			styles: { Code: { id: 'Code', name: 'Code', formatting: {} } },
			warnings: [],
		},
		characterStyles: {
			docDefaults: {},
			styles: {
				Code: {
					id: 'Code',
					name: 'Code',
					type: 'paragraph',
					formatting: { noProof: true, language: 'de-DE' },
				},
			},
			warnings: [],
		},
	});
	expect(stretches[0]).toMatchObject({ skip: true, language: 'de-DE' });
});

it('reads a paragraph again only when it or the styles changed', () => {
	const paragraphs = new ProofingParagraphs();
	const node = schema.nodes.paragraph!.create({ id: 'p' }, [text('one')]);
	const first = paragraphs.read(node, 'body', model);
	expect(paragraphs.read(node, 'body', { ...model })).toBe(first);
	const paragraphStyles = { docDefaults: {}, styles: {}, warnings: [] };
	expect(paragraphs.read(node, 'body', { ...model, paragraphStyles })).not.toBe(first);
});
