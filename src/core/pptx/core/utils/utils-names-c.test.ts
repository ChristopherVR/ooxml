// Names read from an Office file must never resolve to a member of
// Object.prototype (`constructor`, `__proto__`, `toString`, ...). Each case drives a real exported
// function with such a name and expects the same result an unknown name (`notAName`) gives.
import JSZip from 'jszip';
import { describe, expect, it, vi } from 'vitest';

import type { PptxThemeColorScheme, XmlObject } from '../types';
import { THEME_COLOR_SCHEME_KEYS } from '../types';
import { parseChartAxes } from './chart-axis-parser';
import {
	chartContainerAllows,
	chartContainerHasAxes,
	isKnownChartContainer,
} from './chart-container-content-model';
import {
	chartContainerLocalNameToType,
	isChartTypeContainerLocalName,
} from './chart-container-type-map';
import { parseCxValueColors } from './chart-cx-value-colors';
import { chartExTypeFromNeutral } from './chart-ex-from-neutral';
import { parseMarker } from './chart-series-detail-parser';
import { cropShapeForPresetGeometry } from './crop-shape-geometry';
import { parseDataUrlToBytes } from './data-url-utils';
import { inkLengthToPx } from '../../../drawingml/inkml/inkml-ink-space';
import { resolveLayoutDisplayName } from './layout-display-name';
import { parseAlignmentAttr, resolveParagraphAlignment } from './paragraph-properties-parser';
import { repairPptx } from './pptx-validator-repair';
import { reflowSmartArtPictures } from './smartart-picture-reflow';
import { mergeThemeColorOverride } from './theme-override-utils';
import { parseVmlColor } from './vml-color-parser';
import { extractVmlStroke } from './vml-fill-stroke-parser';
import { declareUsedNamespaces } from './xml-namespace-declarations';

const smartArt = vi.hoisted(() => ({ shapes: [] as unknown[] }));
vi.mock('../../../diagram/layout-preview', () => ({
	previewDiagramLayout: () => ({ mode: 'interpreted', drawing: { shapes: smartArt.shapes } }),
}));

const NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];
const CONTROL = 'notAName';

const localName = (key: string): string => key.split(':').at(-1) ?? key;

const xmlLookup = {
	getChildByLocalName(parent: XmlObject | undefined, name: string): XmlObject | undefined {
		for (const key of Object.keys(parent ?? {})) {
			if (localName(key) === name && typeof parent?.[key] === 'object') {
				return parent[key] as XmlObject;
			}
		}
		return undefined;
	},
	getChildrenArrayByLocalName(parent: XmlObject | undefined, name: string): XmlObject[] {
		for (const key of Object.keys(parent ?? {})) {
			if (localName(key) === name) {
				const value = parent?.[key];
				return Array.isArray(value) ? (value as XmlObject[]) : [value as XmlObject];
			}
		}
		return [];
	},
	getScalarChildByLocalName(
		parent: XmlObject | undefined,
		name: string,
	): string | number | boolean | undefined {
		for (const key of Object.keys(parent ?? {})) {
			const value = parent?.[key];
			if (localName(key) === name && typeof value !== 'object') return value;
		}
		return undefined;
	},
};
const colorParser = { parseColor: () => undefined };

describe.each(NAMES)('prototype-member name %s behaves like an unknown name', (name) => {
	it('chart-axis-parser: a plotArea child named like a prototype member is not an axis', () => {
		const plotArea = { [`c:${name}`]: { 'c:axId': { '@_val': '1' } } } as unknown as XmlObject;
		expect(parseChartAxes(plotArea, xmlLookup, colorParser, localName)).toEqual([]);
	});

	it('chart-container-content-model: not a known container, allows nothing, has no axes', () => {
		expect(isKnownChartContainer(name)).toBe(false);
		expect(chartContainerAllows(name, 'ser')).toBe(false);
		expect(chartContainerHasAxes(name)).toBe(false);
	});

	it('chart-container-type-map: not a chart-type container', () => {
		expect(chartContainerLocalNameToType(name)).toBeUndefined();
		expect(isChartTypeContainerLocalName(name)).toBe(false);
	});

	it('chart-cx-value-colors: a cx:pos type named like a prototype member is skipped', () => {
		const series: XmlObject = {
			'cx:valueColorPositions': { 'cx:pos': [{ '@_type': name }, { '@_type': 'min' }] },
		};
		expect(parseCxValueColors(series, xmlLookup)).toEqual({
			valueColorPositions: [{ kind: 'min' }],
		});
	});

	it('chart-ex-from-neutral: a layoutId named like a prototype member falls back to funnel', () => {
		const space = { plotArea: { series: [{ layoutId: name }] } } as never;
		expect(chartExTypeFromNeutral(space)).toBe('funnel');
	});

	it('chart-series-detail-parser: a marker symbol named like a prototype member is auto', () => {
		const marker = parseMarker({ 'c:symbol': { '@_val': name } }, xmlLookup, colorParser);
		expect(marker?.symbol).toBe('auto');
	});

	it('crop-shape-geometry: a preset named like a prototype member is no crop shape', () => {
		expect(cropShapeForPresetGeometry(name)).toBeUndefined();
	});

	it('data-url-utils: a data URL mime named like a prototype member gets the bin extension', () => {
		expect(parseDataUrlToBytes(`data:${name};base64,AAAA`)?.extension).toBe('bin');
	});

	it('inkml-ink-space: a brush unit named like a prototype member is treated as pixels', () => {
		expect(inkLengthToPx(10, name)).toBe(inkLengthToPx(10, CONTROL));
		expect(inkLengthToPx(10, name)).toBe(10);
	});

	it('layout-display-name: a layout type named like a prototype member uses the path label', () => {
		const path = 'ppt/slideLayouts/slideLayout3.xml';
		expect(resolveLayoutDisplayName({ type: name, path })).toBe('Slide Layout 3');
	});

	it('paragraph-properties-parser: an algn named like a prototype member is no alignment', () => {
		expect(parseAlignmentAttr(name)).toBeUndefined();
		expect(resolveParagraphAlignment(name, undefined, false)).toBe('left');
	});

	it('theme-override-utils: an override slot named like a prototype member changes nothing', () => {
		const base = Object.fromEntries(
			THEME_COLOR_SCHEME_KEYS.map((key, index) => [key, `#00000${index.toString(16)}`]),
		) as unknown as PptxThemeColorScheme;
		const merged = mergeThemeColorOverride(base, { bg1: name, accent1: name });
		expect(merged).toEqual(mergeThemeColorOverride(base, { bg1: CONTROL, accent1: CONTROL }));
		expect(merged).toEqual(base);
	});

	it('vml-color-parser: a colour named like a prototype member is no colour', () => {
		expect(parseVmlColor(name)).toBeUndefined();
	});

	it('vml-fill-stroke-parser: arrow and dash names like a prototype member match unknown names', () => {
		const stroke = (value: string) =>
			extractVmlStroke({
				'v:stroke': { '@_startarrow': value, '@_endarrow': value, '@_dashstyle': value },
			});
		expect(stroke(name)).toEqual(stroke(CONTROL));
		expect(stroke(name).connectorStartArrow).toBe('triangle');
		expect(stroke(name).strokeDash).toBeUndefined();
	});

	it('xml-namespace-declarations: an undeclared prefix named like a prototype member gets no xmlns', () => {
		const xml = (prefix: string) =>
			`<?xml version="1.0"?><p:sld xmlns:p="urn:p"><${prefix}:x/></p:sld>`;
		expect(declareUsedNamespaces(xml(name))).toBe(xml(name));
		expect(declareUsedNamespaces(xml(CONTROL))).toBe(xml(CONTROL));
	});

	it('pptx-validator-repair: a zip entry extension named like a prototype member adds no Default', async () => {
		const zip = new JSZip();
		zip.file('ppt/presentation.xml', '<p:presentation xmlns:p="urn:p"/>');
		zip.file(`ppt/media/a.${name}`, 'x');
		const buffer = await zip.generateAsync({ type: 'arraybuffer' });
		const { repaired } = await repairPptx(buffer);
		const ct = await (await JSZip.loadAsync(repaired)).file('[Content_Types].xml')?.async('string');
		expect(ct).not.toContain('native code');
		expect(ct).not.toContain('[object Object]');
		expect(ct).not.toContain(`Extension="${name.toLowerCase()}"`);
	});
});

describe.each(NAMES)('smartart-picture-reflow: name %s', (name) => {
	const color = (value: string) => ({ kind: 'scheme', value, transforms: [] });
	const frame = { x: 0, y: 0, width: 9525, height: 9525 };
	const baseShape = { modelId: 'm1', frame, geometry: 'rect', has3d: false };
	const data = (pictureParts?: Record<string, string>) =>
		({
			nodes: [],
			pictureLayoutSource: { pictures: [{}], ...(pictureParts ? { pictureParts } : {}) },
			pictureScheme: { accent1: '#112233' },
			pictureUrls: {},
			pictureSizes: {},
		}) as never;

	it('a schemeClr fill named like a prototype member resolves to no colour', () => {
		smartArt.shapes = [{ ...baseShape, fill: { kind: 'solid', color: color(name) } }];
		const views = reflowSmartArtPictures(data(), 100, 100);
		expect(views?.[0]?.fillColor).toBeUndefined();
	});

	it('a schemeClr text run named like a prototype member resolves to no colour', () => {
		smartArt.shapes = [
			{
				...baseShape,
				text: { text: 'caption', paragraphs: [{ runs: [{ color: color(name) }] }] },
			},
		];
		const views = reflowSmartArtPictures(data(), 100, 100);
		expect(views?.[0]?.text).toBe('caption');
		expect(views?.[0]?.fontColor).toBeUndefined();
	});

	it('an image part named like a prototype member gets no fill image', () => {
		smartArt.shapes = [{ ...baseShape, fill: { kind: 'picture', relId: 'rId1' } }];
		const views = reflowSmartArtPictures(data({ rId1: name }), 100, 100);
		expect(views?.[0]?.fillImageUrl).toBeUndefined();
		expect(views?.[0]?.fillImageWidth).toBeUndefined();
	});
});
