import { describe, expect, it } from 'vitest';
import { guardItems } from './merge-items';
import { mergeXmlThreeWay, type XmlMergeOptions } from './merge-three-way';
import { parseXml } from './xml';
const options: XmlMergeOptions = {
	keyElement: (element) => element.getAttribute('id') ?? undefined,
	allowText: () => true,
	allowPositional: () => true,
};
const wrapped = (value: string) => `<root>${value}</root>`;
const content = (result: ReturnType<typeof mergeXmlThreeWay>) =>
	result.status === 'merged' ? parseXml(result.xml).documentElement : undefined;
describe('three-way XML merge', () => {
	it('combines distant edits in a long repeated sequence without changing its order', () => {
		const values = Array.from({ length: 1000 }, (_, i) => `<p>Paragraph ${i}</p>`);
		const local = [...values],
			remote = [...values];
		local[0] = '<p>Local first paragraph</p>';
		remote[999] = '<p>Remote last paragraph</p>';
		const root = content(
			mergeXmlThreeWay(
				wrapped(values.join('')),
				wrapped(local.join('')),
				wrapped(remote.join('')),
				options,
			),
		);
		expect(root?.childNodes.length).toBe(1000);
		expect(root?.firstChild?.textContent).toBe('Local first paragraph');
		expect(root?.lastChild?.textContent).toBe('Remote last paragraph');
	});
	it('combines independent properties and leaf text edits', () => {
		const root = content(
			mergeXmlThreeWay(
				'<root a="1"><t>Hello world</t></root>',
				'<root a="2"><t>Hello brave world</t></root>',
				'<root a="1" b="3"><t>Hello world!</t></root>',
				options,
			),
		);
		expect(root?.getAttribute('a')).toBe('2');
		expect(root?.getAttribute('b')).toBe('3');
		expect(root?.textContent).toBe('Hello brave world!');
	});
	it('retains independent keyed insertions with convergent order', () => {
		const b = wrapped('<x id="0"/><x id="9"/>'),
			l = wrapped('<x id="0"/><x id="2"/><x id="9"/>'),
			r = wrapped('<x id="0"/><x id="1"/><x id="9"/>');
		const left = mergeXmlThreeWay(b, l, r, options),
			right = mergeXmlThreeWay(b, r, l, options);
		expect(left.status).toBe('merged');
		expect(left).toEqual(right);
		expect(content(left)?.getElementsByTagName('x').length).toBe(4);
	});
	it('combines a deletion with an independent keyed edit', () => {
		const merged = content(
			mergeXmlThreeWay(
				wrapped('<x id="a">A</x><x id="b">B</x>'),
				wrapped('<x id="b">B</x>'),
				wrapped('<x id="a">A</x><x id="b">Bee</x>'),
				options,
			),
		);
		expect(merged?.textContent).toBe('Bee');
	});
	it.each([
		['<root a="1"/>', '<root a="2"/>', '<root a="3"/>'],
		[wrapped('<x id="a">A</x>'), wrapped(''), wrapped('<x id="a">B</x>')],
		[wrapped('<x>A</x><x>B</x>'), wrapped('<x>B</x><x>A</x>'), wrapped('<x>A!</x><x>B</x>')],
		[
			wrapped('<x>A</x><x>B</x>'),
			wrapped('<x>A</x><x>B</x><x>C</x>'),
			wrapped('<x>A!</x><x>B</x>'),
		],
	])('declines unsafe overlap or structural matching', (b, l, r) => {
		expect(mergeXmlThreeWay(b, l, r, options).status).toBe('unresolved');
	});
	it('refuses duplicate keyed identities and malicious XML', () => {
		expect(
			mergeXmlThreeWay(
				'<root/>',
				wrapped('<x id="a"/><x id="a"/>'),
				wrapped('<x id="b"/>'),
				options,
			).status,
		).toBe('unresolved');
		expect(
			mergeXmlThreeWay('<root/>', '<!DOCTYPE root><root/>', '<root b="2"/>', options).status,
		).toBe('unresolved');
	});
});

describe('a branch that edits, adds and removes unkeyed items at once', () => {
	const resize: XmlMergeOptions = { ...options, allowResize: () => true, guardItems };
	const items = (...values: string[]) => wrapped(values.map((v) => `<p>${v}</p>`).join(''));
	const texts = (b: string, l: string, r: string) => {
		const both = [mergeXmlThreeWay(b, l, r, resize), mergeXmlThreeWay(b, r, l, resize)].map(
			(result) => {
				const root = content(result);
				return root && Array.from(root.childNodes, (node) => node.textContent);
			},
		);
		expect(both[1]).toEqual(both[0]);
		return both[0];
	};
	const base = items('A', 'B', 'C', 'D', 'E');

	it.each([
		['an edit and an insertion', items('A2', 'B', 'new', 'C', 'D', 'E'), 'A2 B new C D E2'],
		['an edit and a deletion', items('A2', 'C', 'D', 'E'), 'A2 C D E2'],
		['a deletion and an insertion of as many', items('B', 'new', 'C', 'D', 'E'), 'B new C D E2'],
		['a move', items('B', 'C', 'A', 'D', 'E'), 'B C A D E2'],
	])('combines %s with an edit elsewhere', (_what, local, expected) => {
		expect(texts(base, local, items('A', 'B', 'C', 'D', 'E2'))?.join(' ')).toBe(expected);
	});

	it('combines two such branches that change different places', () => {
		const local = items('A2', 'one', 'B', 'C', 'D', 'E');
		const remote = items('A', 'B', 'C', 'two', 'three', 'E2');
		expect(texts(base, local, remote)).toEqual(['A2', 'one', 'B', 'C', 'two', 'three', 'E2']);
	});

	it.each([
		[
			'the item it changed',
			items('A2', 'new', 'B', 'C', 'D', 'E'),
			items('A3', 'B', 'C', 'D', 'E'),
		],
		['the item it removed', items('new', 'C', 'D', 'E'), items('A3', 'B', 'C', 'D', 'E')],
		[
			'the place it added to',
			items('A2', 'B', 'x', 'C', 'D', 'E'),
			items('A', 'B', 'y', 'C', 'D', 'E'),
		],
		['the item it moved', items('B', 'C', 'A', 'D', 'E'), items('A3', 'B', 'C', 'D', 'E')],
	])('asks when the other branch also changed %s', (_what, local, remote) => {
		expect(texts(base, local, remote)).toBeUndefined();
	});

	it('asks when both changed that much and one removed what the other changed', () => {
		const local = items('A2', 'B', 'D', 'E');
		const remote = items('A', 'B', 'C2', 'D', 'E', 'new');
		expect(texts(base, local, remote)).toBeUndefined();
		// Removed by both, but perhaps moved and changed by one.
		expect(texts(base, local, items('A', 'B', 'D', 'E', 'new'))).toBeUndefined();
		// Without anything new in either, it is only removed.
		expect(texts(base, items('A', 'B', 'D', 'E'), items('A', 'B', 'D'))).toEqual(['A', 'B', 'D']);
	});

	it('asks when both moved one item, with an edit or without', () => {
		const four = items('A', 'B', 'C', 'D');
		const last = items('B', 'C', 'D', 'A');
		expect(texts(four, last, items('B', 'C', 'A', 'D'))).toBeUndefined();
		expect(texts(four, last, items('B', 'C', 'A2', 'D'))).toBeUndefined();
		expect(texts(four, last, items('B', 'C', 'D'))).toBeUndefined();
		// The same move in both is one move.
		expect(texts(four, last, last)).toEqual(['B', 'C', 'D', 'A']);
	});

	it('asks when one added text beside an item the other moved', () => {
		const five = items('H', 'P', 'X', 'Y', 'Z');
		const moved = items('X', 'Y', 'Z', 'H', 'P');
		expect(texts(five, moved, items('H', 'P', 'P2', 'X', 'Y', 'Z'))).toBeUndefined();
		expect(texts(five, moved, items('H', 'P', 'P2', 'P3', 'X', 'Y', 'Z'))).toBeUndefined();
		expect(texts(five, moved, items('H0', 'H', 'P', 'X', 'Y', 'Z'))).toBeUndefined();
		// Away from the moved items it is clear where the new one goes.
		expect(texts(five, moved, items('H', 'P', 'X', 'Y', 'new', 'Z'))).toEqual([
			'X',
			'Y',
			'new',
			'Z',
			'H',
			'P',
		]);
	});

	it('keeps equal items the versions add or remove in different places', () => {
		expect(texts(items('A', 'B'), items('A', 'x', 'B'), items('A', 'B', 'x'))).toEqual([
			'A',
			'x',
			'B',
			'x',
		]);
	});

	it('asks when both move one item to different lists, or one adds beside a moved one', () => {
		const cells = (one: string[], two: string[], three: string[]) =>
			wrapped(
				[one, two, three]
					.map((cell, at) => `<c id="${at}">${cell.map((v) => `<p>${v}</p>`).join('')}</c>`)
					.join(''),
			);
		const from = cells(['A', 'B'], ['C'], ['D']);
		const result = mergeXmlThreeWay(
			from,
			cells(['B'], ['C', 'A'], ['D']),
			cells(['B'], ['C'], ['D', 'A']),
			resize,
		);
		expect(result.status).toBe('unresolved');
		const status = (l: string, r: string) => mergeXmlThreeWay(from, l, r, resize).status;
		const beside = cells(['A', 'A+', 'B'], ['C'], ['D']);
		expect(status(cells(['B'], ['C', 'A'], ['D']), beside)).toBe('unresolved');
		expect(status(cells(['B'], ['C', 'A2'], ['D']), beside)).toBe('unresolved');
		// Removed, and nowhere else: the addition stays.
		expect(status(cells(['B'], ['C'], ['D']), beside)).toBe('merged');
		// Equal short texts in two cells are two answers, not one that moved.
		expect(
			status(cells(['A', 'B'], ['C', 'Yes'], ['D']), cells(['A', 'B'], ['C'], ['D', 'Yes'])),
		).toBe('merged');
	});

	it('asks when one adds an item among several the other changed', () => {
		const four = items('A', 'B', 'C', 'D');
		const shifted = items('B2', 'C2', 'N', 'D');
		expect(texts(four, shifted, items('A', 'X', 'B', 'C', 'D'))).toBeUndefined();
		expect(texts(four, shifted, items('A', 'C', 'D'))).toBeUndefined();
		expect(texts(four, shifted, items('A', 'B', 'C', 'D', 'X'))).toEqual([
			'B2',
			'C2',
			'N',
			'D',
			'X',
		]);
		expect(texts(four, items('A2', 'B', 'C', 'D'), items('A', 'X', 'B', 'C', 'D'))).toEqual([
			'A2',
			'X',
			'B',
			'C',
			'D',
		]);
	});

	it('asks when both edit one item and move it in place of another one', () => {
		const lists = (...values: string[][]) =>
			wrapped(
				values.map((v, at) => `<c id="${at}">${v.map((p) => `<p>${p}</p>`).join('')}</c>`).join(''),
			);
		const status = (l: string, r: string) =>
			mergeXmlThreeWay(lists(['A', 'B'], ['C'], ['D']), l, r, resize).status;
		expect(status(lists(['B'], ['A1'], ['D']), lists(['B'], ['C'], ['A2']))).toBe('unresolved');
		// Also when their list has another change of one version.
		expect(status(lists(['B2'], ['A1'], ['D']), lists(['B'], ['C'], ['A2']))).toBe('unresolved');
		// Taken out by both, with nothing of its kind it could have become.
		expect(status(lists(['B'], ['C'], []), lists(['B'], [], ['D']))).toBe('merged');
	});

	it('lets one version format every item while the other adds or rewrites one', () => {
		const large = (...values: string[]) => wrapped(values.map((v) => `<p s="2">${v}</p>`).join(''));
		const three = items('A', 'B', 'C');
		expect(texts(three, large('A', 'B', 'C'), items('A', 'X', 'B', 'C'))).toEqual([
			'A',
			'X',
			'B',
			'C',
		]);
		expect(texts(three, large('A', 'B', 'C'), items('A', 'B2', 'C'))).toEqual(['A', 'B2', 'C']);
		// Two new texts in a row may be a shift, so the format of one has no certain place.
		const bold = wrapped('<p>A</p><p s="b">B</p><p>C</p>');
		expect(texts(three, items('B2', 'N', 'C'), bold)).toBeUndefined();
		expect(texts(three, items('B2', 'N', 'C'), wrapped('<p>A</p><p>B</p><p s="b">C</p>'))).toEqual([
			'B2',
			'N',
			'C',
		]);
	});

	it('keeps a block of identified items together', () => {
		const list = (...ids: string[]) => wrapped(ids.map((id) => `<x id="${id}">${id}</x>`).join(''));
		const root = content(
			mergeXmlThreeWay(list('0'), list('0', '1', '3'), list('0', '2', '4'), options),
		);
		expect(Array.from(root!.childNodes, (node) => node.textContent)).toEqual([
			'0',
			'1',
			'3',
			'2',
			'4',
		]);
	});

	it('asks when two versions bring one unique name', () => {
		const named = {
			...resize,
			uniqueNames: (e: Element) => [e.getAttribute('n') ?? ''].filter(Boolean),
		};
		const from = wrapped('<p>A</p><p>B</p>');
		const l = wrapped('<p n="mark">A</p><p>B</p>');
		expect(mergeXmlThreeWay(from, l, wrapped('<p>A</p><p n="mark">B</p>'), named).status).toBe(
			'unresolved',
		);
		expect(mergeXmlThreeWay(from, l, wrapped('<p>A</p><p n="other">B</p>'), named).status).toBe(
			'merged',
		);
	});

	it('asks when the item one branch removed may be back under a new identity', () => {
		const remote = wrapped('<p id="1">A</p><p id="2">B2</p><p>C</p><p>D</p><p>E</p>');
		expect(texts(base, items('A', 'C', 'D', 'E'), remote)).toBeUndefined();
	});

	it('asks when equal items leave more than one way to match them', () => {
		const same = items('', 'A', '');
		expect(texts(same, items('A2', ''), items('x', 'A', ''))).toBeUndefined();
	});

	it('asks for lists too long to compare', () => {
		const many = Array.from({ length: 3000 }, (_, i) => (i % 2 ? '' : `P${i}`));
		const local = ['new', ...many.slice(0, -1), 'end', 'last'];
		const remote = [...many.slice(0, 1), 'x', ...many.slice(2)];
		expect(texts(items(...many), items(...local), items(...remote))).toBeUndefined();
	});
});

describe('XML child sequence constraints', () => {
	it('declines incomparable unkeyed additions without an explicit sequence', () => {
		expect(mergeXmlThreeWay('<root/>', '<root><fill/></root>', '<root><line/></root>').status).toBe(
			'unresolved',
		);
	});

	it('uses schema positions for independently added singleton children in either peer order', () => {
		const ordered: XmlMergeOptions = {
			childOrder: (element) => ({ fill: 0, line: 1 })[element.localName as 'fill' | 'line'],
		};
		for (const [left, right] of [
			['<root><fill/></root>', '<root><line/></root>'],
			['<root><line/></root>', '<root><fill/></root>'],
		]) {
			const result = mergeXmlThreeWay('<root/>', left!, right!, ordered);
			expect(result.status).toBe('merged');
			expect(Array.from(content(result)?.childNodes ?? []).map((node) => node.nodeName)).toEqual([
				'fill',
				'line',
			]);
		}
	});

	it('declines concurrent alternatives that share one singleton position', () => {
		expect(
			mergeXmlThreeWay('<root/>', '<root><solid/></root>', '<root><gradient/></root>', {
				childOrder: () => 0,
			}).status,
		).toBe('unresolved');
	});
});
