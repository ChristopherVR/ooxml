import { describe, expect, it } from 'vitest';
import { createDocument, type Comment, type DocumentModel } from '../model';
import { ownMarkup, withOwnMarkup } from './shared-markup';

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
