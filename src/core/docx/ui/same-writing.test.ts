import { describe, expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import type { Comment } from '../model';
import { sameWriting, type WordWriting } from './same-writing';

const schema = new Schema({
	nodes: {
		doc: {
			content: 'paragraph+',
			attrs: {
				marginLeft: { default: 96 },
				trackChanges: { default: false },
				sectionParts: { default: null },
				styleCatalogs: { default: null },
			},
		},
		paragraph: {
			content: 'text*',
			attrs: { id: { default: '' }, numId: { default: null }, listLabelText: { default: null } },
		},
		text: {},
	},
});
const paragraph = (text: string, attrs = {}) => schema.node('paragraph', attrs, schema.text(text));
const LISTS: Record<number, unknown> = {
	1: [{ lvlText: '%1.', start: 1 }],
	2: [{ lvlText: '•', start: 1 }],
	3: [{ start: 1, lvlText: '%1.' }],
	4: [{ lvlText: '%1.', start: 1 }],
};
const writing = (
	attrs: object | null,
	paragraphs = [paragraph('one')],
	comments: Comment[] = [],
): WordWriting => ({
	doc: schema.node('doc', attrs, paragraphs),
	comments,
	list: (numId) => LISTS[numId],
});
const lists = (...numIds: (number | null)[]) =>
	writing(
		null,
		numIds.map((numId, index) => paragraph('one', { numId, id: `${numId}-${index}` })),
	);

describe('whether two documents say the same', () => {
	it('is so for other ids, another order of the same JSON and what is not in a room', () => {
		const parts = (text: string) => ({ sectionParts: text });
		expect(
			sameWriting(
				writing({ ...parts('[{"id":"a","type":"header","text":"H"}]'), styleCatalogs: 'mine' }, [
					paragraph('one', { id: 'a', listLabelText: '1.' }),
				]),
				writing(parts('[{"text":"H","type":"header","titlePage":false,"id":"b"}]'), [
					paragraph('one', { id: 'b' }),
				]),
			),
		).toBe(true);
	});

	it('is so for the usual page setup, whether it is written down or not', () => {
		const page = { sectionParts: '[{"endsAtBlockId":"p1"}]' };
		expect(sameWriting(writing(null), writing(page))).toBe(true);
	});

	it.each([
		['the text', writing(null, [paragraph('two')])],
		['a paragraph more', writing(null, [paragraph('one'), paragraph('one')])],
		['a page margin', writing({ marginLeft: 200 })],
		['tracking of changes', writing({ trackChanges: true })],
		['a header', writing({ sectionParts: '[{"text":"H"}]' })],
		['a list', lists(1)],
		['a comment', writing(null, undefined, [{ id: 'c', author: 'Ada', text: 'x' }])],
	])('is not so for another state of %s', (_name, other) => {
		const one = writing(null);
		expect(sameWriting(one, one)).toBe(true);
		expect(sameWriting(one, other)).toBe(false);
		expect(sameWriting(other, one)).toBe(false);
	});

	it('takes text for text, also one that looks like JSON', () => {
		const [one, other] = ['{"a":1,"b":2}', '{"b":2,"a":1}'];
		expect(sameWriting(writing(null, [paragraph(one!)]), writing(null, [paragraph(other!)]))).toBe(
			false,
		);
	});

	it.each([
		['other numbers of lists that look the same', lists(1, 2, 1), lists(3, 2, 3), true],
		['numbers instead of bullets', lists(1), lists(2), false],
		['one list where there were two', lists(1, 4), lists(1, 1), false],
		['two lists where there was one', lists(1, 1), lists(1, 4), false],
		['no list where there was one', lists(1), lists(0), false],
		['a list nobody defined, by any number', lists(8), lists(9), true],
	])('sees %s as it is', (_name, one, other, same) => {
		expect(sameWriting(one, other)).toBe(same);
	});

	it('compares comments in any order, with who wrote them and whether they are resolved', () => {
		const a: Comment = { id: 'a', author: 'Ada', text: 'x' };
		const b: Comment = { id: 'b', author: 'Bob', text: 'y' };
		const of = (...comments: Comment[]) => writing(null, undefined, comments);
		expect(sameWriting(of(a, b), of(b, { ...a, resolved: false }))).toBe(true);
		expect(sameWriting(of(a, b), of({ ...a, resolved: true }, b))).toBe(false);
		expect(sameWriting(of(a, b), of(a, { ...b, author: 'Eve' }))).toBe(false);
	});
});
