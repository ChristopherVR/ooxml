import { describe, expect, it } from 'vitest';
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
	const resize: XmlMergeOptions = { ...options, allowResize: () => true };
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
		// Removed by both, the item is gone; what each added beside it stays.
		expect(texts(base, local, items('A', 'B', 'D', 'E', 'new'))).toEqual([
			'A2',
			'B',
			'D',
			'E',
			'new',
		]);
		expect(texts(base, local, items('A', 'B', 'D', 'E2'))).toEqual(['A2', 'B', 'D', 'E2']);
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
