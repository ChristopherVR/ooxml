// The shared pieces of range markers: matching source markers to edges and the anchor list helpers.
import { describe, expect, it } from 'vitest';
import { matchEdgeMarkers } from './range-markers';
import { sameAnchorList, withWholeParagraphRanges, type TextAnchor } from './text-anchors';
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
