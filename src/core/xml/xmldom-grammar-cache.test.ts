// @ts-expect-error the library ships no declarations for its internal grammar module
import grammar from '@xmldom/xmldom/lib/grammar.js';
import { describe, expect, it } from 'vitest';
import { cacheXmldomGrammar, installXmldomGrammarCache } from './xmldom-grammar-cache';
import { buildXml, forEachDescendantNS, parseXml } from './xml';

type Reg = (...parts: (string | RegExp)[]) => RegExp;

describe('xmldom grammar cache', () => {
	it('is installed on the library and returns one RegExp per distinct arguments', () => {
		const g = grammar as { reg: Reg; QName_group: RegExp; S_OPT: RegExp };
		const a = g.reg('^', g.QName_group, g.S_OPT, '$');
		expect(g.reg('^', g.QName_group, g.S_OPT, '$')).toBe(a);
		expect(g.reg('^', g.QName_group)).not.toBe(a);
		expect(a.test('w:p ')).toBe(true);
		expect(a.test('1bad')).toBe(false);
	});

	it('keeps no state between parses (names are not remembered)', () => {
		const q = (grammar as { QName_exact: RegExp }).QName_exact;
		expect(q.constructor).toBe(RegExp);
		for (const name of ['w:p', 'a', 'x:y-z.1']) expect(q.test(name)).toBe(true);
		for (const name of ['', '1a', 'a:b:c', 'a b']) expect(q.test(name)).toBe(false);
		expect(() => parseXml('<a:b xmlns:a="urn:a" a:1="x"/>')).toThrow(/Invalid/);
	});

	it('does not install twice or on a layout without reg', () => {
		expect(installXmldomGrammarCache()).toBe(false);
		expect(cacheXmldomGrammar(grammar as never)).toBe(false);
		expect(cacheXmldomGrammar({})).toBe(false);
	});

	it('parses to the same tree, errors included', () => {
		const xml = '<a:r xmlns:a="urn:a"><a:b x="1">t</a:b ><a:c/></a:r>';
		expect(buildXml(parseXml(xml))).toBe(xml.replace('</a:b >', '</a:b>'));
		expect(() => parseXml('<a><b></a>')).toThrow(/Invalid/);
		expect(() => parseXml('<a></1a>')).toThrow(/Invalid/);
	});
});

describe('forEachDescendantNS', () => {
	it('visits matching descendants in document order, not the root', () => {
		const doc = parseXml(
			'<r xmlns:a="urn:a" xmlns:b="urn:b"><a:x id="1"><a:x id="2"/></a:x><b:x id="3"/><a:y><a:x id="4"/></a:y></r>',
		);
		const seen: string[] = [];
		forEachDescendantNS(
			doc,
			(e) => e.localName === 'x' && e.namespaceURI === 'urn:a',
			(e) => seen.push(e.getAttribute('id') ?? ''),
		);
		expect(seen).toEqual(['1', '2', '4']);
		const root = doc.documentElement!;
		const inside: string[] = [];
		forEachDescendantNS(
			root.firstChild as never,
			(e) => e.localName === 'x',
			(e) => inside.push(e.getAttribute('id') ?? ''),
		);
		expect(inside).toEqual(['2']);
	});
});
