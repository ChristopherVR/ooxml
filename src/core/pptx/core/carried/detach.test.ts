import { describe, expect, it } from 'vitest';

import type { ConnectorPptxElement, PptxElement } from '../types';
import { detach, detachConnectors, type LeftOutReason } from './detach';

const box = { x: 0, y: 0, width: 100, height: 50 };
const element = (fields: Record<string, unknown>): PptxElement =>
	({ id: 'one', ...box, ...fields }) as unknown as PptxElement;
const lost = (...ids: string[]) => new Map(ids.map((id): [string, LeftOutReason] => [id, 'part']));

describe('detach', () => {
	it('takes a picture fill out of the markup and leaves the shape', () => {
		const rawXml = {
			'p:spPr': {
				'a:prstGeom': { '@_prst': 'rect' },
				'a:blipFill': { 'a:blip': { '@_r:embed': 'rId5' }, 'a:stretch': {} },
			},
		};
		const shape = element({ type: 'shape', shapeType: 'rect', rawXml });
		const { element: left, reasons } = detach(shape, lost('rId5'), false);
		expect([...reasons]).toStrictEqual(['part']);
		expect(left?.rawXml).toStrictEqual({ 'p:spPr': { 'a:prstGeom': { '@_prst': 'rect' } } });
		// The markup can be that of an undo step as well.
		expect(rawXml['p:spPr']['a:blipFill']).toBeDefined();
	});

	it('takes links to a place of the file out of the text and keeps web links', () => {
		const run = (link: object) => ({ 'a:rPr': { 'a:hlinkClick': link }, 'a:t': 'Go' });
		const shape = element({
			type: 'text',
			rawXml: {
				'p:txBody': {
					'a:p': {
						'a:r': [
							run({ '@_r:id': 'rId2', '@_action': 'ppaction://hlinksldjump' }),
							run({ '@_r:id': 'rId3' }),
						],
					},
				},
			},
			textSegments: [
				{
					text: 'Go',
					style: { bold: true, hyperlink: 'slide2.xml', hyperlinkTargetSlideIndex: 1 },
				},
				{ text: 'Go', style: { hyperlink: 'https://example.test/' } },
			],
			actionClick: { action: 'ppaction://hlinksldjump', targetSlideIndex: 1 },
		});
		const { element: left, reasons } = detach(shape, new Map(), true);
		expect([...reasons]).toStrictEqual(['slideLink']);
		expect(JSON.stringify(left)).not.toContain('sldjump');
		expect(left).toMatchObject({
			textSegments: [{ style: { bold: true } }, { style: { hyperlink: 'https://example.test/' } }],
		});
		expect(left).not.toHaveProperty('textSegments.0.style.hyperlinkTargetSlideIndex');
		expect(left?.actionClick).toBeUndefined();
	});

	it('makes a chart again from its data when its part is lost', () => {
		const chart = element({
			type: 'chart',
			rawXml: { 'a:graphic': { 'a:graphicData': { 'c:chart': { '@_r:id': 'rId2' } } } },
			chartData: {
				chartType: 'bar',
				categories: ['A'],
				series: [{ name: 'S', values: [1] }],
				chartPartPath: 'ppt/charts/chart1.xml',
				chartRelationshipId: 'rId2',
			},
		});
		const { element: left, reasons } = detach(chart, lost('rId2'), false);
		expect([...reasons]).toStrictEqual(['part', 'rebuilt']);
		expect(left?.rawXml).toBeUndefined();
		expect(left).toMatchObject({ chartData: { categories: ['A'] } });
		expect(left).not.toHaveProperty('chartData.chartPartPath');
		expect(left).not.toHaveProperty('chartData.chartRelationshipId');
	});

	it('gives nothing for an element that shows nothing without its part', () => {
		const picture = element({
			type: 'picture',
			rawXml: { 'p:blipFill': { 'a:blip': { '@_r:embed': 'rId2' } } },
		});
		const { element: left, reasons } = detach(picture, lost('rId2'), false);
		expect(left).toBeUndefined();
		expect([...reasons]).toStrictEqual(['part', 'element']);
	});

	it('keeps an element of which every id is still good', () => {
		const picture = element({
			type: 'picture',
			rawXml: { 'p:blipFill': { 'a:blip': { '@_r:embed': 'rId2' } } },
		});
		const { element: left, reasons } = detach(picture, lost('rId9'), true);
		expect(left?.rawXml).toStrictEqual({ 'p:blipFill': { 'a:blip': { '@_r:embed': 'rId2' } } });
		expect(reasons.size).toBe(0);
	});
});

it('lets connectors go of shapes that are not among the elements', () => {
	const connector = element({
		type: 'connector',
		shapeStyle: {
			strokeWidth: 2,
			connectorStartConnection: { shapeId: '7', connectionSiteIndex: 1 },
			connectorEndConnection: { shapeId: '8', connectionSiteIndex: 3 },
		},
	}) as ConnectorPptxElement;
	const style = connector.shapeStyle;
	const inGroup = element({ type: 'shape', id: 'two', shapeId: '7' });
	detachConnectors([connector, element({ type: 'group', id: 'three', children: [inGroup] })]);
	expect(connector.shapeStyle).toStrictEqual({
		strokeWidth: 2,
		connectorStartConnection: { shapeId: '7', connectionSiteIndex: 1 },
		connectorEndConnection: null,
	});
	expect(style?.connectorEndConnection).not.toBeNull();
});
