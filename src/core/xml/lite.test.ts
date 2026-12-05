import { describe, expect, it } from 'vitest';
import {
	LiteDeclinedError,
	LiteDocument,
	LiteElement,
	XMLNS_NS,
	XML_NS,
	liteChildElements,
	parseLiteDocument,
	parseLiteFragment,
	parseReadOnlyXml,
	sliceInnerSourceXml,
	sliceSourceXml,
} from './lite';
import {
	XmlLimitError,
	buildXml,
	elements,
	forEachDescendantNS,
	parseXml,
	type XmlElement,
} from './xml';

interface Shape {
	name: string;
	ns: string | null;
	attrs: Record<string, string>;
	text: string;
	children: Shape[];
}

const X = 'urn:main';

/** The parts of an element the readers look at, from either implementation. */
function shape(element: XmlElement): Shape {
	const attrs: Record<string, string> = {};
	if (element instanceof LiteElement) {
		for (let i = 0; i < element.attrs.length; i += 2)
			attrs[element.attrs[i] as string] = element.attrs[i + 1] as string;
	} else {
		for (const a of Array.from(element.attributes))
			if (!a.name.startsWith('xmlns')) attrs[a.name] = a.value;
	}
	return {
		name: element.localName,
		ns: element.namespaceURI,
		attrs,
		text: element.textContent ?? '',
		children: elements(element).map(shape),
	};
}

/** Fragments the light reader leaves to the full parser. */
const DECLINED: [string, string][] = [
	['an entity named after an Object member', '<t>&constructor;</t>'],
	['an attribute entity named after an Object member', '<t a="&toString;"/>'],
	['an element prefix named after an Object member', '<constructor:row/>'],
	['an attribute prefix named after an Object member', '<row toString:a="1"/>'],
	['an undeclared element prefix', '<y:row/>'],
	['a namespace declaration', '<row xmlns="urn:other"/>'],
	['a prefixed namespace declaration', '<row xmlns:y="urn:y"/>'],
	['a comment with -- inside', '<row/><!-- a -- b -->'],
	['a comment ending in -', '<row/><!-- a --->'],
	['an unterminated comment', '<row/><!-- note'],
	['unterminated CDATA', '<t><![CDATA[x</t>'],
	['CDATA quoting a DTD', '<t><![CDATA[<!DOCTYPE x>]]></t>'],
	['a comment quoting an entity declaration', '<row/><!-- <!ENTITY x "y"> -->'],
	['a declaration', '<!DOCTYPE x><row/>'],
	['a processing instruction', '<?pi x?><row/>'],
	['an unknown entity', '<t>&nbsp;</t>'],
	['a bare ampersand', '<t>a & b</t>'],
	['an unclosed element', '<row><c>'],
	['a mismatched end tag', '<row></c>'],
	['a stray end tag', '</row>'],
	['an unquoted attribute', '<row r=1/>'],
	['a duplicate attribute', '<row r="1" r="2"/>'],
	['a < in an attribute', '<row r="<"/>'],
	['a missing space between attributes', '<row r="1"s="2"/>'],
	['an undeclared attribute prefix', '<row y:a="1"/>'],
];

const lite = (inner: string, namespaces: Record<string, string> = { '': X }) =>
	parseLiteFragment(inner, new LiteElement('data', 'data', X), namespaces);

/** Parses `inner` both ways (inside a root declaring `decl`) and returns the two shapes. */
function both(inner: string, decl = `xmlns="${X}"`) {
	const dom = parseXml(`<root ${decl}><data>${inner}</data></root>`).documentElement;
	const data = elements(dom)[0] as XmlElement;
	const namespaces: Record<string, string> = {};
	for (const m of decl.matchAll(/xmlns(?::(\w+))?="([^"]*)"/g)) namespaces[m[1] ?? ''] = m[2] ?? '';
	const parsed = lite(inner, namespaces);
	return {
		dom: shape(data).children,
		lite: parsed ? shape(parsed.asElement()).children : undefined,
	};
}

describe('parseLiteFragment', () => {
	it('reads elements, attributes and text like the DOM parser', () => {
		const { dom, lite: light } = both(
			`<row r="1" spans="1:3"><c r="A1" t="inlineStr"><is><t xml:space="preserve"> a &amp; b </t></is></c><c r="B1"><f>SUM(A1:A2)&gt;0</f><v>3</v></c><c r="C1"/></row>`,
		);
		expect(light).toEqual(dom);
		expect(dom[0]?.children[0]?.children[0]?.text).toBe(' a & b ');
	});

	it('decodes character references and normalizes line endings and attribute whitespace', () => {
		const inner = `<t a="x\ty\nz&#10;">l1\r\nl2\rl3&#13;&#x41;&#66;&apos;&quot;&lt;</t>`;
		const { dom, lite: light } = both(inner);
		expect(light).toEqual(dom);
		expect(light?.[0]?.text).toBe('l1\nl2\nl3\rAB\'"<');
		expect(light?.[0]?.attrs['a']).toBe('x y z\n');
	});

	it('preserves Unicode separators in XML 1.0 text and attributes', () => {
		const separators = 'a\u0085b\u2028c\u2029d';
		const { dom, lite: light } = both('<t a="' + separators + '">' + separators + '</t>');
		expect(light).toEqual(dom);
		expect(light?.[0]?.text).toBe(separators);
		expect(light?.[0]?.attrs['a']).toBe(separators);
	});

	it('normalizes XML 1.1 external line endings but preserves paragraph separators', () => {
		const xml = '<?xml version="1.1"?><t>a\r\u0085b\u0085c\u2028d\u2029e</t>';
		const expected = 'a\nb\nc\nd\u2029e';
		expect(parseLiteDocument(xml).documentElement?.textContent).toBe(expected);
		expect(parseXml(xml).documentElement?.textContent).toBe(expected);
	});

	it('resolves element prefixes through the namespaces in scope', () => {
		const { dom, lite: light } = both(
			`<x:row r="2"><x:c r="A2"><x:v>1</x:v></x:c><c/></x:row>`,
			`xmlns:x="${X}"`,
		);
		expect(light).toEqual(dom);
		expect(light?.[0]?.ns).toBe(X);
		expect(light?.[0]?.children[1]?.ns).toBeNull();
	});

	it('keeps prefixed attributes under their qualified name', () => {
		const parsed = lite('<row r="1" x14ac:dyDescent="0.25" xml:space="preserve"/>', {
			'': X,
			x14ac: 'urn:x14ac',
		});
		const row = parsed?.childNodes[0] as LiteElement;
		expect(row.getAttribute('x14ac:dyDescent')).toBe('0.25');
		expect(row.hasAttribute('r')).toBe(true);
		expect(row.hasAttribute('s')).toBe(false);
		expect(row.getAttribute('s')).toBeNull();
	});

	it('skips comments and reads CDATA text like the DOM parser', () => {
		const inner = [
			'<!-- before --><row r="1"><!-- in a row -->',
			'<c r="A1" t="inlineStr"><!-- in a cell --><is><t>a<!-- in text -->b</t></is></c>',
			'<c r="B1"><f><![CDATA[IF(A1<2,"x & y","]]")]]></f><v>1<![CDATA[]]>2</v></c>',
			'<c r="C1" t="inlineStr"><is><t><![CDATA[ line\r\nnext <b> ]]>tail &amp; more</t></is></c>',
			'</row><!-- <row r="9"/> --><row r="2"/><!---->',
		].join('');
		const { dom, lite: light } = both(inner);
		expect(light).toEqual(dom);
		expect(dom[0]?.children[2]?.children[0]?.children[0]?.text).toBe(' line\nnext <b> tail & more');
		expect(dom.map((row) => row.attrs.r)).toEqual(['1', '2']);
	});

	it.each(DECLINED)('declines %s', (_, inner) => {
		expect(lite(inner)).toBeUndefined();
	});
});

describe('liteChildElements', () => {
	it('yields the elements parseLiteFragment reads, one at a time', () => {
		const inner = [
			'<!-- before --><row r="1"><c r="A1"><v>1</v></c></row>\n',
			'<row r="2"/><![CDATA[text]]><x:row r="3"><c><![CDATA[a<b]]></c></x:row>',
		].join('');
		const namespaces = { '': X, x: X };
		const whole = parseLiteFragment(inner, new LiteElement('data', 'data', X), namespaces);
		const rows = liteChildElements(inner, namespaces);
		const first = rows.next();
		expect(first.done).toBe(false);
		expect(shape(first.value as XmlElement)).toEqual(shape(elements(whole!.asElement())[0]!));
		expect([...rows].map(shape)).toEqual(elements(whole!.asElement()).slice(1).map(shape));
	});

	it.each(DECLINED)('throws a LiteDeclinedError for %s', (_, inner) => {
		expect(() => [...liteChildElements(inner, { '': X })]).toThrow(LiteDeclinedError);
	});
});

describe('parseLiteDocument', () => {
	it('parses BOM, XML declaration, comments, CDATA, and nested namespace scopes', () => {
		const xml = [
			'\uFEFF<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n',
			'<!-- leading comment -->\r\n',
			'<c:root xmlns="urn:default" xmlns:c="urn:chart" xmlns:r="urn:rel" r:id="rId1" plain="v1">',
			'<child xml:space="preserve" attr="x">hello &amp; <![CDATA[<world>]]></child>',
			'<sub xmlns="urn:inner" xmlns:x="urn:x" x:k="1" k="2"><leaf/><empty xmlns=""/></sub>',
			'<after/>',
			'</c:root><!-- trailing -->',
		].join('');

		const doc = parseLiteDocument(xml, { recordSpans: true });
		const root = doc.documentElement;
		expect(root.tagName).toBe('c:root');
		expect(root.nodeName).toBe('c:root');
		expect(root.prefix).toBe('c');
		expect(root.localName).toBe('root');
		expect(root.namespaceURI).toBe('urn:chart');

		// Default namespace does NOT apply to unprefixed attributes (XML Namespaces 1.0 section 6.2).
		expect(root.getAttribute('plain')).toBe('v1');
		expect(root.getAttributeNS(null, 'plain')).toBe('v1');
		expect(root.getAttributeNS('', 'plain')).toBe('v1');
		expect(root.getAttributeNS('urn:default', 'plain')).toBeNull();
		expect(root.getAttributeNS('urn:chart', 'plain')).toBeNull();

		// Prefixed attributes resolve through active namespace scope.
		expect(root.getAttribute('r:id')).toBe('rId1');
		expect(root.getAttributeNS('urn:rel', 'id')).toBe('rId1');
		expect(root.hasAttributeNS('urn:rel', 'id')).toBe(true);
		expect(root.hasAttributeNS('urn:rel', 'missing')).toBe(false);

		// Root attributes list matches DOM shape (including xmlns declarations).
		const attrList = Array.from(root.attributes);
		expect(attrList).toContainEqual({
			name: 'xmlns',
			localName: 'xmlns',
			prefix: null,
			namespaceURI: XMLNS_NS,
			value: 'urn:default',
		});
		expect(attrList).toContainEqual({
			name: 'xmlns:c',
			localName: 'c',
			prefix: 'xmlns',
			namespaceURI: XMLNS_NS,
			value: 'urn:chart',
		});
		expect(attrList).toContainEqual({
			name: 'r:id',
			localName: 'id',
			prefix: 'r',
			namespaceURI: 'urn:rel',
			value: 'rId1',
		});
		// NamedNodeMap-compatible item() and getNamedItem() accessors.
		expect(root.attributes.item(0)).toEqual(attrList[0]);
		expect(root.attributes.item(999)).toBeNull();
		expect(root.attributes.getNamedItem('r:id')?.value).toBe('rId1');
		expect(root.attributes.getNamedItemNS('urn:rel', 'id')?.value).toBe('rId1');

		// xml:* implicitly binds to XML_NS; child inherits default namespace.
		const child = root.firstChild as LiteElement;
		expect(child.localName).toBe('child');
		expect(child.prefix).toBeNull();
		expect(child.namespaceURI).toBe('urn:default');
		expect(child.getAttributeNS(XML_NS, 'space')).toBe('preserve');
		expect(child.hasAttributeNS(XML_NS, 'space')).toBe(true);
		expect(child.getAttributeNS('urn:default', 'attr')).toBeNull();
		expect(child.getAttributeNS(null, 'attr')).toBe('x');
		expect(child.textContent).toBe('hello & <world>');

		// Nested namespace override and unbinding (`xmlns=""`), then pop on close.
		const sub = child.nextSibling as LiteElement;
		expect(sub.namespaceURI).toBe('urn:inner');
		expect(sub.getAttributeNS('urn:x', 'k')).toBe('1');
		expect(sub.getAttributeNS(null, 'k')).toBe('2');
		expect(sub.getAttributeNS('urn:inner', 'k')).toBeNull();
		const leaf = sub.firstChild as LiteElement;
		expect(leaf.namespaceURI).toBe('urn:inner');
		const empty = leaf.nextSibling as LiteElement;
		expect(empty.namespaceURI).toBeNull();

		const after = sub.nextSibling as LiteElement;
		expect(after.localName).toBe('after');
		expect(after.namespaceURI).toBe('urn:default');
		expect(after.nextSibling).toBeNull();

		// getElementsByTagNameNS on document and element.
		expect(doc.getElementsByTagNameNS('urn:chart', 'root')).toHaveLength(1);
		expect(root.getElementsByTagNameNS('urn:chart', 'root')).toHaveLength(0);
		expect(root.getElementsByTagNameNS('urn:inner', '*').map((e) => e.localName)).toEqual([
			'sub',
			'leaf',
		]);
		expect(root.getElementsByTagNameNS('*', 'leaf')).toHaveLength(1);

		// Source spans slice accurately.
		expect(sliceSourceXml(sub.asElement())).toBe(
			'<sub xmlns="urn:inner" xmlns:x="urn:x" x:k="1" k="2"><leaf/><empty xmlns=""/></sub>',
		);
		expect(sliceInnerSourceXml(sub.asElement())).toBe('<leaf/><empty xmlns=""/>');
		expect(sliceSourceXml(after.asElement())).toBe('<after/>');
		expect(sliceInnerSourceXml(after.asElement())).toBe('');
	});

	it('resolves attributes declared before their xmlns binding on the same element', () => {
		const doc = parseLiteDocument('<p:root a:val="42" xmlns:a="urn:a" xmlns:p="urn:p"/>');
		const root = doc.documentElement;
		expect(root.namespaceURI).toBe('urn:p');
		expect(root.getAttributeNS('urn:a', 'val')).toBe('42');
	});

	it('serializes LiteElement subtrees via buildXml with inherited namespaces', () => {
		const xml =
			'<w:document xmlns:w="urn:w" xmlns:r="urn:r"><w:body><w:p w:rsidR="1" r:id="rId2"><w:t>a &amp; b</w:t></w:p></w:body></w:document>';
		const doc = parseLiteDocument(xml);
		const para = doc.getElementsByTagNameNS('urn:w', 'p')[0]!;
		const serialized = buildXml(para.asElement());
		const reparsed = parseXml(serialized).documentElement;
		expect(reparsed.namespaceURI).toBe('urn:w');
		expect(reparsed.getAttributeNS('urn:w', 'rsidR')).toBe('1');
		expect(reparsed.getAttributeNS('urn:r', 'id')).toBe('rId2');
		expect(reparsed.textContent).toBe('a & b');
	});

	it('strictly rejects DOCTYPE and ENTITY declarations inline', () => {
		expect(() =>
			parseLiteDocument('<!DOCTYPE a [<!ENTITY x "y">]><a>&x;</a>', { label: 'Chart' }),
		).toThrow('Chart XML with DTD or entity declarations is not supported');
		expect(() => parseLiteDocument('<!-- <!ENTITY x "y"> --><a/>')).toThrow(
			'OOXML XML with DTD or entity declarations is not supported',
		);
		expect(() => parseLiteDocument('<a><![CDATA[<!DOCTYPE x>]]></a>')).toThrow(
			'OOXML XML with DTD or entity declarations is not supported',
		);
	});

	it('enforces maxDepth, maxNodes, maxInputBytes, and maxAttributeBytes inline', () => {
		const deep = `<r>${'<a>'.repeat(12)}${'</a>'.repeat(12)}</r>`;
		expect(() => parseLiteDocument(deep, { limits: { maxDepth: 5 } })).toThrow(XmlLimitError);
		expect(() => parseLiteDocument(deep, { limits: { maxDepth: 5 } })).toThrow(
			expect.objectContaining({ limit: 'maxDepth', maximum: 5 }),
		);

		const wide = `<r>${'<a/>'.repeat(10)}</r>`;
		expect(() => parseLiteDocument(wide, { limits: { maxNodes: 6 } })).toThrow(
			expect.objectContaining({ limit: 'maxNodes', maximum: 6 }),
		);

		expect(() => parseLiteDocument('<r>abcdef</r>', { limits: { maxInputBytes: 8 } })).toThrow(
			expect.objectContaining({ limit: 'maxInputBytes', maximum: 8 }),
		);

		expect(() =>
			parseLiteDocument('<r a="123456" b="7890"/>', { limits: { maxAttributeBytes: 8 } }),
		).toThrow(expect.objectContaining({ limit: 'maxAttributeBytes', maximum: 8 }));
	});

	it('parseReadOnlyXml uses LiteDocument on normal XML and falls back to parseXml on PIs', () => {
		const fast = parseReadOnlyXml('<root xmlns="urn:x"><item k="1">ok</item></root>');
		expect(fast).toBeInstanceOf(LiteDocument);
		expect(fast.documentElement.localName).toBe('root');

		// Processing instruction inside document declines to full parseXml transparently.
		const fallback = parseReadOnlyXml('<root><?pi data?><item>ok</item></root>');
		expect(fallback).not.toBeInstanceOf(LiteDocument);
		expect(fallback.documentElement.localName).toBe('root');
		expect(fallback.documentElement.textContent).toBe('ok');

		// Security limits and DTD rejection propagate without fallback swallowing.
		expect(() => parseReadOnlyXml('<!DOCTYPE x><root/>')).toThrow(/DTD or entity/);
		expect(() => parseReadOnlyXml('<r><a/><b/><c/></r>', { maxNodes: 2 })).toThrow(XmlLimitError);
	});

	it('traverses LiteElement nextSibling and forEachDescendantNS in linear time with mixed text', () => {
		const count = 4000;
		const parts: string[] = ['<root xmlns="urn:x">leading text'];
		for (let i = 0; i < count; i++) parts.push(`<item id="${i}">t${i}</item>gap`);
		parts.push('</root>');
		const doc = parseLiteDocument(parts.join(''));
		const root = doc.documentElement;

		// Walk siblings via nextSibling without O(N^2) indexOf scans.
		let siblingElements = 0;
		for (const child of root.childNodes) {
			if (child instanceof LiteElement) {
				expect(child._siblingIndex).toBeGreaterThanOrEqual(0);
				if (child.nextSibling !== undefined) siblingElements++;
			}
		}
		expect(siblingElements).toBe(count);

		// forEachDescendantNS visits all element descendants in document order, skipping text nodes.
		const visitedDoc: string[] = [];
		forEachDescendantNS(
			doc.asDocument(),
			(el) => el.localName === 'item',
			(el) => visitedDoc.push(el.getAttribute('id') ?? ''),
		);
		expect(visitedDoc.length).toBe(count);
		expect(visitedDoc[0]).toBe('0');
		expect(visitedDoc[count - 1]).toBe(String(count - 1));

		const visitedEl: string[] = [];
		forEachDescendantNS(
			root.asElement(),
			(el) => el.localName === 'item',
			(el) => visitedEl.push(el.getAttribute('id') ?? ''),
		);
		expect(visitedEl.length).toBe(count);
	});
});

describe('LiteElement.removeChild', () => {
	it('removes a child element from navigation and serialization, as the DOM does', () => {
		const root = parseLiteDocument('<r xmlns="urn:x"><a/><b/><c/></r>', {
			recordSpans: true,
		}).documentElement;
		const [a, b, c] = elements(root as unknown as XmlElement) as unknown as LiteElement[];
		expect(a!.nextSibling).toBe(b);
		expect(root.removeChild(b!)).toBe(b);
		expect(b!.parentNode).toBeNull();
		expect(a!.nextSibling).toBe(c);
		expect(buildXml(root as unknown as XmlElement)).toBe('<r xmlns="urn:x"><a/><c/></r>');
		expect(() => root.removeChild(b!)).toThrow();
	});
});
