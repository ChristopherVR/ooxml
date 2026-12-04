import { describe, expect, it } from 'vitest';

import type { DrawingColor } from '../../../drawingml/types';
import { drawingColorXml } from '../../../drawingml/write-color';
import { elements, parseXml } from '../../../xml/index';
import type { XmlObject } from '../types';
import {
	drawingColorObject,
	readPptxChartStyleDefinition,
	resolvePptxChartStyleDefinition,
} from './chart-style-definition-parser';

function parseChartStyleDefinition(
	root: XmlObject,
	lookup: Parameters<typeof readPptxChartStyleDefinition>[1],
	resolveScheme: Parameters<typeof resolvePptxChartStyleDefinition>[1],
	parseFill: Parameters<typeof resolvePptxChartStyleDefinition>[2],
) {
	const style = readPptxChartStyleDefinition(root, lookup);
	return style && resolvePptxChartStyleDefinition(style, resolveScheme, parseFill);
}

const xmlLookup = {
	getChildByLocalName(parent: XmlObject | undefined, name: string): XmlObject | undefined {
		if (!parent) {
			return undefined;
		}
		const key = Object.keys(parent).find((k) => k.replace(/^.*:/u, '') === name);
		return key ? (parent[key] as XmlObject | undefined) : undefined;
	},
};

const resolveSchemeColor = (node: unknown): string | undefined => {
	const val = (node as XmlObject | undefined)?.['@_val'];
	return val ? `#${val}` : undefined;
};

const parseColor = (fillNode: XmlObject | undefined): string | undefined => {
	const srgb = fillNode?.['a:srgbClr'] as XmlObject | undefined;
	return srgb?.['@_val'] ? `#${srgb['@_val']}` : undefined;
};

describe('parseChartStyleDefinition', () => {
	it('parses cs:defRPr size/bold/italic/colour on cs:title', () => {
		const styleRoot: XmlObject = {
			'cs:title': {
				'cs:defRPr': {
					'@_sz': '1862',
					'@_b': '1',
					'@_i': '0',
					'a:solidFill': { 'a:srgbClr': { '@_val': '112233' } },
				},
			},
		};
		expect(
			parseChartStyleDefinition(styleRoot, xmlLookup, resolveSchemeColor, parseColor),
		).toStrictEqual({
			title: { fontSize: 18.62, bold: true, italic: false, color: '#112233' },
		});
	});

	it('falls back to cs:fontRef scheme colour when cs:defRPr has no own fill', () => {
		const styleRoot: XmlObject = {
			'cs:axisTitle': {
				'cs:fontRef': { '@_idx': 'minor', 'a:schemeClr': { '@_val': 'tx1' } },
				'cs:defRPr': { '@_sz': '1197' },
			},
		};
		const result = parseChartStyleDefinition(styleRoot, xmlLookup, resolveSchemeColor, parseColor);
		expect(result?.axisTitle).toStrictEqual({ fontSize: 11.97, color: '#tx1' });
	});

	it('resolves one parsed style against each chart theme', () => {
		const style = readPptxChartStyleDefinition(
			{ 'cs:title': { 'cs:fontRef': { '@_idx': 'minor', 'a:schemeClr': { '@_val': 'tx1' } } } },
			xmlLookup,
		);
		if (!style) throw new Error('Expected a chart style');
		expect(resolvePptxChartStyleDefinition(style, () => '#112233', parseColor)).toStrictEqual({
			title: { color: '#112233' },
		});
		expect(resolvePptxChartStyleDefinition(style, () => '#445566', parseColor)).toStrictEqual({
			title: { color: '#445566' },
		});
	});

	it('resolves cs:lnRef and cs:fillRef scheme colours', () => {
		const styleRoot: XmlObject = {
			'cs:gridlineMajor': { 'cs:lnRef': { '@_idx': '1', 'a:schemeClr': { '@_val': 'accent1' } } },
			'cs:chartArea': { 'cs:fillRef': { '@_idx': '0', 'a:schemeClr': { '@_val': 'bg1' } } },
		};
		const result = parseChartStyleDefinition(styleRoot, xmlLookup, resolveSchemeColor, parseColor);
		expect(result?.gridlineMajor).toStrictEqual({ lineColor: '#accent1' });
		expect(result?.chartArea).toStrictEqual({ fillColor: '#bg1' });
	});

	it('parses a directly-authored cs:spPr/a:ln/@w as lineWidth (C2 wave-1 skip)', () => {
		const styleRoot: XmlObject = {
			'cs:dataPointLine': {
				'cs:lnRef': { '@_idx': '2', 'a:schemeClr': { '@_val': 'accent1' } },
				'cs:spPr': { 'a:ln': { '@_w': '28575' } },
			},
		};
		const result = parseChartStyleDefinition(styleRoot, xmlLookup, resolveSchemeColor, parseColor);
		expect(result?.dataPointLine).toStrictEqual({ lineColor: '#accent1', lineWidth: 2.25 });
	});

	it('ignores cs:spPr/a:ln with no @w or a non-positive width', () => {
		const styleRoot: XmlObject = {
			'cs:dataPoint': { 'cs:spPr': { 'a:ln': {} } },
		};
		expect(
			parseChartStyleDefinition(styleRoot, xmlLookup, resolveSchemeColor, parseColor),
		).toBeUndefined();
	});

	it('returns undefined when none of the known parts are present', () => {
		expect(
			parseChartStyleDefinition(
				{ 'cs:unknownPart': {} },
				xmlLookup,
				resolveSchemeColor,
				parseColor,
			),
		).toBeUndefined();
	});
});

/** The object tree reading `drawingColorXml(color)` back gave, as resolution used to build it. */
function viaXml(color: DrawingColor): { element: string; raw: XmlObject } {
	const element = parseXml(drawingColorXml(color)).documentElement;
	const raw: XmlObject = {};
	for (const attribute of Array.from(element.attributes))
		if (attribute.localName !== 'xmlns' && attribute.prefix !== 'xmlns')
			raw[`@_${attribute.localName}`] = attribute.value;
	for (const transform of elements(element))
		raw[`a:${transform.localName}`] = transform.hasAttribute('val')
			? { '@_val': transform.getAttribute('val') ?? '' }
			: {};
	return { element: element.localName, raw };
}

describe('drawingColorObject', () => {
	const colors: DrawingColor[] = [
		{ kind: 'srgb', value: '4472C4', transforms: [] },
		{
			kind: 'scheme',
			value: 'tx1',
			transforms: [
				{ name: 'lumMod', value: '65000' },
				{ name: 'lumOff', value: '35000' },
			],
		},
		{ kind: 'system', value: 'windowText', fallback: '000000', transforms: [] },
		{ kind: 'system', value: 'window', transforms: [{ name: 'alpha', value: '50%' }] },
		{ kind: 'preset', value: 'red', transforms: [{ name: 'inv', value: '' }] },
		{ kind: 'scrgb', value: '50000,0,100000', transforms: [{ name: 'gamma', value: '' }] },
		{ kind: 'hsl', value: '120,100%', transforms: [] },
		{
			kind: 'scheme',
			value: 'accent1',
			transforms: [
				{ name: 'shade', value: '50000' },
				{ name: 'satMod', value: '120000' },
				{ name: 'shade', value: '90000' },
			],
		},
		{ kind: 'srgb', value: 'FF0000', fallback: 'ignored', transforms: [] },
	];
	it.each(colors.map((color) => [JSON.stringify(color), color] as const))(
		'builds what reading the colour XML gave for %s',
		(_name, color) => {
			expect(drawingColorObject(color)).toStrictEqual(viaXml(color));
		},
	);
	it('refuses a transform name the XML writer refuses', () => {
		const color: DrawingColor = {
			kind: 'srgb',
			value: '000000',
			transforms: [{ name: 'a b', value: '' }],
		};
		expect(() => drawingColorObject(color)).toThrow('Invalid DrawingML transform');
		expect(() => drawingColorXml(color)).toThrow('Invalid DrawingML transform');
	});
});
