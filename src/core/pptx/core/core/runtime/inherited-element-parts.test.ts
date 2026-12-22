import { describe, expect, it } from 'vitest';
import type { PptxElement, PptxSlide, XmlObject } from '../../types';
import {
	dropOutsideConnections,
	giveFreeShapeIds,
	inheritedElementParts,
} from './inherited-element-parts';

const LAYOUT = 'ppt/slideLayouts/slideLayout1.xml';

const shape = (id: string, source?: string): PptxElement =>
	({
		id,
		type: 'shape',
		x: 0,
		y: 0,
		width: 1,
		height: 1,
		rawXml: { 'p:spPr': {} },
		...(source && { relationshipSourcePath: source }),
	}) as PptxElement;

const slideOf = (...elements: PptxElement[]): PptxSlide => ({
	id: 'ppt/slides/slide1.xml',
	rId: 'rId1',
	slideNumber: 1,
	elements,
});

describe('inheritedElementParts', () => {
	it('lists what was read from another part, and detaches its markup in place', () => {
		const pasted = shape('layout-pasted', 'ppt/slides/slide1.xml');
		const markup = pasted.rawXml;
		const slide = slideOf(shape('own', LAYOUT), shape('layout-home', LAYOUT), pasted);
		const parts = inheritedElementParts(
			[slide],
			() => LAYOUT,
			() => true,
			() => false,
		);
		expect(parts).toStrictEqual([
			{ id: LAYOUT, elements: [pasted], template: true, inherited: true },
		]);
		expect(parts[0]!.elements[0]).toBe(pasted);
		expect(pasted.rawXml).not.toBe(markup);
	});

	it('leaves a shape alone that the save does not write', () => {
		const stale = shape('layout-stale', 'ppt/slideLayouts/slideLayout2.xml');
		expect(
			inheritedElementParts(
				[slideOf(stale)],
				() => LAYOUT,
				() => false,
				() => true,
			),
		).toStrictEqual([]);
	});

	it('does not compare the shapes a deck was loaded with', () => {
		const asked: string[] = [];
		inheritedElementParts(
			[slideOf(shape('layout-layout-shape-1', LAYOUT), shape('layout-layout-shape-2'))],
			() => LAYOUT,
			({ id }) => asked.push(id) > 0,
			() => false,
		);
		expect(asked).toStrictEqual([]);
	});

	it('lists a copy made on the same part, and drops what it was glued to there', () => {
		const copy = {
			...shape('layout-copy', LAYOUT),
			type: 'connector',
			shapeStyle: { connectorStartConnection: { shapeId: '7', connectionSiteIndex: 1 } },
			rawXml: {
				'p:nvCxnSpPr': {
					'p:cNvPr': { '@_id': '3' },
					'p:cNvCxnSpPr': { 'a:stCxn': { '@_id': '7', '@_idx': '1' } },
				},
			},
		} as unknown as PptxElement;
		const parts = inheritedElementParts(
			[slideOf(copy)],
			() => LAYOUT,
			() => true,
			() => true,
		);
		expect(parts[0]!.elements).toStrictEqual([copy]);
		expect(copy.rawXml).toStrictEqual({
			'p:nvCxnSpPr': { 'p:cNvPr': { '@_id': '3' }, 'p:cNvCxnSpPr': {} },
		});
		expect(copy).toMatchObject({ shapeStyle: { connectorStartConnection: null } });
	});

	it('keeps the ends that name a shape of the same pasted group', () => {
		const connector = {
			...shape('layout-line'),
			type: 'connector',
			shapeStyle: {
				connectorStartConnection: { shapeId: 'layout-box', connectionSiteIndex: 0 },
				connectorEndConnection: { shapeId: '7', connectionSiteIndex: 0 },
			},
		} as unknown as PptxElement;
		const group = {
			...shape('layout-group'),
			type: 'group',
			children: [shape('layout-box'), connector],
		} as unknown as PptxElement;
		dropOutsideConnections(group);
		expect(connector).toMatchObject({
			shapeStyle: {
				connectorStartConnection: { shapeId: 'layout-box' },
				connectorEndConnection: null,
			},
		});
	});
});

describe('giveFreeShapeIds', () => {
	const sp = (id: string): XmlObject => ({ 'p:nvSpPr': { 'p:cNvPr': { '@_id': id } } });

	it('renumbers only what is taken, and follows it in the new shape', () => {
		const tree: XmlObject = { 'p:sp': [sp('2'), sp('7')] };
		const group: XmlObject = {
			'p:nvGrpSpPr': { 'p:cNvPr': { '@_id': '9' } },
			'p:sp': [sp('2')],
			'p:cxnSp': [
				{
					'p:nvCxnSpPr': {
						'p:cNvPr': { '@_id': '3' },
						'p:cNvCxnSpPr': { 'a:stCxn': { '@_id': '2', '@_idx': '0' } },
					},
				},
			],
		};
		giveFreeShapeIds(group, tree);
		expect(tree).toStrictEqual({ 'p:sp': [sp('2'), sp('7')] });
		expect(group).toMatchObject({
			'p:nvGrpSpPr': { 'p:cNvPr': { '@_id': '9' } },
			'p:sp': [sp('10')],
			'p:cxnSp': [
				{
					'p:nvCxnSpPr': {
						'p:cNvPr': { '@_id': '3' },
						'p:cNvCxnSpPr': { 'a:stCxn': { '@_id': '10', '@_idx': '0' } },
					},
				},
			],
		});
	});
});
