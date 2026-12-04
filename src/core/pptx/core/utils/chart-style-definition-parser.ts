/** Compatibility adapter: shared XML chart-style reader and formatting precedence. */
import { XMLBuilder } from 'fast-xml-parser';
import { CHART_COLOR_STYLE_NS } from '../../../chart/color-style';
import { readChartStyle } from '../../../chart/read-style';
import {
	CHART_STYLE_PARTS,
	resolveChartStyleDefinition,
	type ChartStyleDefinition,
} from '../../../chart/style-definition';
import type { DrawingColor } from '../../../drawingml/types';
import { NS } from '../../../xml/index';
import type { PptxChartStyleDefinition, XmlObject } from '../types';

interface XmlLookupLike {
	getChildByLocalName: (parent: XmlObject | undefined, name: string) => XmlObject | undefined;
}
type ResolveSchemeColor = (schemeClrNode: unknown) => string | undefined;
type ParseColor = (fillNode: XmlObject | undefined) => string | undefined;

const CS_CHILDREN = new Set(['defRPr', 'lnRef', 'fillRef', 'effectRef', 'fontRef', 'spPr']);
const styleBuilder = new XMLBuilder({ ignoreAttributes: false, attributeNamePrefix: '@_' });
function normalize(value: unknown): unknown {
	if (Array.isArray(value)) return value.map(normalize);
	if (!value || typeof value !== 'object') return value;
	return Object.fromEntries(
		Object.entries(value).map(([key, item]) => {
			if (key.startsWith('@_') || key.startsWith('#')) return [key, item];
			const local = key.replace(/^.*:/u, '');
			return [`${CS_CHILDREN.has(local) ? 'cs' : 'a'}:${local}`, normalize(item)];
		}),
	);
}

export function readPptxChartStyleDefinition(
	styleRoot: XmlObject,
	xmlLookup: XmlLookupLike,
): ChartStyleDefinition | undefined {
	const parts: Record<string, unknown> = { '@_xmlns:cs': CHART_COLOR_STYLE_NS, '@_xmlns:a': NS.a };
	for (const name of CHART_STYLE_PARTS) {
		const node = xmlLookup.getChildByLocalName(styleRoot, name);
		if (node) parts[`cs:${name}`] = normalize(node);
	}
	return readChartStyle(styleBuilder.build({ 'cs:chartStyle': parts }));
}

const COLOR_ELEMENTS = {
	srgb: 'srgbClr',
	scheme: 'schemeClr',
	system: 'sysClr',
	preset: 'prstClr',
	scrgb: 'scrgbClr',
	hsl: 'hslClr',
} as const;

/**
 * `color` as the object tree the package parser reads for its `drawingColorXml` element: the
 * element's attributes, then one `a:<transform>` child per transform (a later transform of the
 * same name replaces an earlier one, as reading that element did). Built directly, without
 * writing and re-parsing the XML of every colour of every chart style.
 */
export function drawingColorObject(color: DrawingColor): { element: string; raw: XmlObject } {
	const raw: XmlObject = {};
	if (color.kind === 'scrgb' || color.kind === 'hsl') {
		const keys = color.kind === 'scrgb' ? ['r', 'g', 'b'] : ['hue', 'sat', 'lum'];
		const values = color.value.split(',');
		keys.forEach((key, i) => {
			raw[`@_${key}`] = values[i] ?? '0';
		});
	} else raw['@_val'] = color.value;
	if (color.fallback !== undefined && color.kind === 'system') raw['@_lastClr'] = color.fallback;
	for (const transform of color.transforms) {
		if (!/^[A-Za-z_][\w.-]*$/u.test(transform.name))
			throw new Error(`Invalid DrawingML transform ${transform.name}`);
		raw[`a:${transform.name}`] = transform.value !== '' ? { '@_val': transform.value } : {};
	}
	return { element: COLOR_ELEMENTS[color.kind], raw };
}

export function resolvePptxChartStyleDefinition(
	style: ChartStyleDefinition,
	resolveSchemeColor: ResolveSchemeColor,
	parseColor: ParseColor,
): PptxChartStyleDefinition | undefined {
	return resolveChartStyleDefinition(style, (color) => {
		const { element, raw } = drawingColorObject(color);
		if (color.kind === 'scheme') return resolveSchemeColor(raw);
		const fill: XmlObject = {};
		fill[`a:${element}`] = raw;
		return parseColor(fill);
	});
}
