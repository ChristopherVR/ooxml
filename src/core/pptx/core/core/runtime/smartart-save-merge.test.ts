import { describe, expect, it } from 'vitest';

import type { XmlObject } from '../../types';
import { MAX_SMARTART_NODES } from '../builders/smart-art-text-helpers';
import {
	mergeSmartArtConnectionXml,
	mergeSmartArtPointXml,
	synthesizeNewSmartArtStructuralPoints,
	unreadSmartArtNodeIds,
} from './smartart-save-merge';

describe('the merge of an edited diagram into its data part', () => {
	it('keeps the nodes beyond the number the model holds', () => {
		const points: XmlObject[] = Array.from({ length: MAX_SMARTART_NODES + 2 }, (_, index) => ({
			'@_modelId': `n${index}`,
		}));
		const unread = unreadSmartArtNodeIds(points);
		expect([...unread]).toEqual([`n${MAX_SMARTART_NODES}`, `n${MAX_SMARTART_NODES + 1}`]);
		// All the nodes the model held are deleted but one.
		const merged = mergeSmartArtPointXml(points, [{ id: 'n0', text: '' }], false, unread);
		expect(merged.map((point) => point['@_modelId'])).toEqual(['n0', ...unread]);
	});

	it('gives connections with the same ends each their own element', () => {
		const edge = (modelId: string): XmlObject => ({
			'@_modelId': modelId,
			'@_type': 'presOf',
			'@_srcId': 'a',
			'@_destId': 'p',
			'@_srcOrd': '0',
			'@_destOrd': '0',
		});
		const wanted = { sourceId: 'a', destId: 'p', type: 'presOf', srcOrd: 0, destOrd: 0 };
		const merged = mergeSmartArtConnectionXml(
			[edge('one'), edge('two')],
			[wanted, wanted, wanted],
			() => 'made',
		);
		expect(merged.map((cxn) => cxn['@_modelId'])).toEqual(['one', 'two', 'made']);
	});

	it('writes an assistant that Undo brought back as an assistant', () => {
		const points: XmlObject[] = [
			{ '@_modelId': 'doc', '@_type': 'doc' },
			{
				'@_modelId': 'root',
				'@_type': 'pres',
				'dgm:prSet': { '@_presAssocID': 'doc', '@_presName': 'hierChild1' },
			},
		];
		const { pts } = synthesizeNewSmartArtStructuralPoints(
			points,
			[{ '@_type': 'presOf', '@_srcId': 'doc', '@_destId': 'root', '@_presId': 'urn:layout' }],
			[{ id: 'aide', text: 'Aide', parentId: 'doc', nodeType: 'asst' }],
			[{ sourceId: 'doc', destId: 'aide', srcOrd: 0 }],
			() => 'made',
		);
		expect(pts.find((point) => point['@_modelId'] === 'aide')?.['@_type']).toBe('asst');
	});
});

describe('mergeSmartArtPointXml with points that share an id', () => {
	it('gives each point the text of its own node', () => {
		const point = (text: string): XmlObject => ({
			'@_modelId': '1',
			'dgm:t': { 'a:p': { 'a:r': { 'a:t': text } } },
		});
		const merged = mergeSmartArtPointXml(
			[point('one'), point('two')],
			[
				{ id: '1', text: 'one' },
				{ id: '1', text: 'changed' },
			],
		);
		expect(merged).toStrictEqual([point('one'), point('changed')]);
	});
});
