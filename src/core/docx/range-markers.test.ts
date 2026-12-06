// The shared pieces of range markers: matching source markers to edges, the anchor list helpers
// and the edge rules table that the bookmark and comment editors follow.
import { describe, expect, it } from 'vitest';
import { StepMap } from 'prosemirror-transform';
import { matchEdgeMarkers } from './range-markers';
import { edgeAssoc, RANGE_RULES, type RangeRules } from './range-rules';
import { sameAnchorList, withWholeParagraphRanges, type TextAnchor } from './text-anchors';
import { mapAnchors, type PlacedAnchor } from './ui/anchor-mapping';
import { parseXml, type XmlElement } from './xml';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const elements = (xml: string): XmlElement[] =>
	Array.from(parseXml(`<w:p xmlns:w="${W}">${xml}</w:p>`).documentElement.childNodes).filter(
		(node): node is XmlElement => node.nodeType === 1,
	);
const edgeOf = (element: XmlElement) => {
	const name = element.getAttribute('w:id');
	if (!name) return undefined;
	return { name, edge: element.localName === 'start' ? ('start' as const) : ('end' as const) };
};

describe('matchEdgeMarkers', () => {
	it('reuses the first source marker of each edge, in the order of the wanted edges', () => {
		const [a, b, c, d] = elements(
			'<w:start w:id="x"/><w:end w:id="x"/><w:start w:id="x"/><w:other/>',
		).map((element) => ({ element }));
		const matched = matchEdgeMarkers([a!, b!, c!, d!], edgeOf, [
			{ name: 'x', edge: 'end', position: 4 },
			{ name: 'x', edge: 'start', position: 1 },
			{ name: 'y', edge: 'start', position: 2 },
		]);
		expect(matched.map(({ edge, source }) => [edge.edge, edge.name, source])).toEqual([
			['end', 'x', b],
			['start', 'x', a],
			['start', 'y', undefined],
		]);
	});

	it('gives a name one start and one end', () => {
		const [start] = elements('<w:start w:id="x"/>').map((element) => ({ element }));
		const matched = matchEdgeMarkers([start!], edgeOf, [
			{ name: 'x', edge: 'start', position: 0 },
			{ name: 'x', edge: 'start', position: 3 },
		]);
		expect(matched).toEqual([{ edge: { name: 'x', edge: 'start', position: 0 }, source: start }]);
	});
});

describe('anchor lists', () => {
	const range: TextAnchor[] = [
		{ name: 'a', edge: 'start', offset: 1 },
		{ name: 'a', edge: 'end', offset: 3 },
	];

	it('compares edges, offsets and block anchors, with no list the same as an empty one', () => {
		expect(
			sameAnchorList(
				range,
				range.map((anchor) => ({ ...anchor })),
			),
		).toBe(true);
		expect(sameAnchorList(range, [range[0]!, { ...range[1]!, offset: 4 }])).toBe(false);
		expect(sameAnchorList(range, [range[0]!, { ...range[1]!, block: true }])).toBe(false);
		expect(sameAnchorList(null, [])).toBe(true);
		expect(sameAnchorList(undefined, range)).toBe(false);
	});

	it('puts a name without anchors around the whole paragraph, once', () => {
		expect(withWholeParagraphRanges(range, ['a', 'b', 'b'], 7)).toEqual([
			...range,
			{ name: 'b', edge: 'start', offset: 0 },
			{ name: 'b', edge: 'end', offset: 7 },
		]);
	});
});

describe('the range edge rules', () => {
	it('keep text typed at a bookmark start inside it and every other edge outside', () => {
		expect(edgeAssoc(RANGE_RULES.bookmark, 'start')).toBe(-1);
		expect(edgeAssoc(RANGE_RULES.bookmark, 'end')).toBe(-1);
		expect(edgeAssoc(RANGE_RULES.comment, 'start')).toBe(1);
		expect(edgeAssoc(RANGE_RULES.comment, 'end')).toBe(-1);
	});

	it('move anchors by the rules they are given', () => {
		const anchors: PlacedAnchor[] = [
			{ name: 'r', edge: 'start', offset: 0, pos: 5 },
			{ name: 'r', edge: 'end', offset: 0, pos: 8 },
		];
		const typeAt = (pos: number) => new StepMap([pos, 0, 1]);
		const at = (rules: RangeRules = RANGE_RULES.bookmark, pos = 5) =>
			mapAnchors(anchors, [typeAt(pos)], rules).map((anchor) => anchor.pos);
		expect(at()).toEqual([5, 9]);
		expect(at(RANGE_RULES.comment)).toEqual([6, 9]);
		expect(at(RANGE_RULES.bookmark, 8)).toEqual([5, 8]);
		expect(at(RANGE_RULES.comment, 8)).toEqual([5, 8]);
	});
});
