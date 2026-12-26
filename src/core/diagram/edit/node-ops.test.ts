import { describe, expect, it } from 'vitest';

import type { DiagramNode } from '../model/node';
import {
	addDiagramNodeAbove,
	addDiagramNodeAfter,
	addDiagramNodeBefore,
	addDiagramNodeBelow,
	removeDiagramNode,
	setDiagramNodeText,
} from './node-ops';
import {
	demoteDiagramNode,
	moveDiagramNode,
	moveDiagramNodeToIndex,
	promoteDiagramNode,
} from './node-order';
import { reflowDiagramLayout } from './reflow';
import type { DiagramEditableData, DiagramEditShape } from './types';

type Data = DiagramEditableData<DiagramNode, DiagramEditShape> & { title: string };

let counter = 0;
const options = { createModelId: () => `{N${++counter}}` };

function data(): Data {
	counter = 0;
	return {
		title: 'kept',
		nodes: [
			{ id: 'a', text: 'A', parentId: 'doc' },
			{ id: 'b', text: 'B', parentId: 'doc' },
			{ id: 'b1', text: 'B1', parentId: 'b' },
		],
		connections: [
			{ sourceId: 'doc', destId: 'a', type: 'parOf', srcOrd: 0, destOrd: 0 },
			{ sourceId: 'doc', destId: 'b', type: 'parOf', srcOrd: 1, destOrd: 0 },
			{ sourceId: 'b', destId: 'b1', type: 'parOf', srcOrd: 0, destOrd: 0 },
		],
		drawingShapes: [{ id: 's', text: 'A' }],
	};
}

const order = (next: Data) => next.nodes.map((node) => `${node.id}<${node.parentId ?? ''}`);

describe('diagram node operations', () => {
	it('adds before and after a sibling with injected ids, keeping the caller type', () => {
		const after = addDiagramNodeAfter(data(), 'New', 'a', options);
		expect(after.title).toBe('kept');
		expect(order(after)).toEqual(['a<doc', '{N1}<doc', 'b<doc', 'b1<b']);
		expect(after.connections?.at(-1)).toEqual({
			sourceId: 'doc',
			destId: '{N1}',
			type: 'parOf',
			srcOrd: 1,
			destOrd: 0,
		});
		expect(after.drawingShapes).toEqual([]);
		expect(after.drawingDirty).toBe(true);
		expect(order(addDiagramNodeBefore(data(), 'New', 'b', options))).toEqual([
			'a<doc',
			'{N1}<doc',
			'b<doc',
			'b1<b',
		]);
	});

	it('adds below (child) and above (new parent in the target place)', () => {
		expect(order(addDiagramNodeBelow(data(), 'a', 'Child', options))).toEqual([
			'a<doc',
			'{N1}<a',
			'b<doc',
			'b1<b',
		]);
		const above = addDiagramNodeAbove(data(), 'b', 'Boss', options);
		expect(order(above)).toEqual(['a<doc', '{N1}<doc', 'b<{N1}', 'b1<b']);
		expect(above.connections).toEqual([
			{ sourceId: 'doc', destId: 'a', type: 'parOf', srcOrd: 0, destOrd: 0 },
			{ sourceId: '{N1}', destId: 'b', type: 'parOf', srcOrd: 0, destOrd: 0 },
			{ sourceId: 'b', destId: 'b1', type: 'parOf', srcOrd: 0, destOrd: 0 },
			{ sourceId: 'doc', destId: '{N1}', type: 'parOf', srcOrd: 1, destOrd: 0 },
		]);
		expect(addDiagramNodeAbove(data(), 'missing', 'x', options).nodes).toHaveLength(3);
	});

	it('leaves a node its own edge and transitions when another is put above it', () => {
		const read = data();
		read.connections![1] = {
			...read.connections![1]!,
			modelId: 'edge',
			parentTransitionId: 'par',
			siblingTransitionId: 'sib',
		};
		const edges = addDiagramNodeAbove(read, 'b', 'Boss', options).connections!;
		expect(edges.find((edge) => edge.destId === 'b')).toMatchObject({
			sourceId: '{N1}',
			modelId: 'edge',
			parentTransitionId: 'par',
			siblingTransitionId: 'sib',
		});
		expect(edges.find((edge) => edge.destId === '{N1}')?.modelId).toBeUndefined();
	});

	it('removes, moves, promotes and demotes', () => {
		expect(order(removeDiagramNode(data(), 'b'))).toEqual(['a<doc', 'b1<doc']);
		expect(order(moveDiagramNode(data(), 'b', -1))).toEqual(['b<doc', 'b1<b', 'a<doc']);
		expect(order(promoteDiagramNode(data(), 'b1'))).toEqual(['a<doc', 'b<doc', 'b1<doc']);
		expect(order(demoteDiagramNode(data(), 'b'))).toEqual(['a<doc', 'b<a', 'b1<b']);
	});

	it('writes the order of siblings into the connections, which the layout and the file read', () => {
		const children = (next: Data, parent: string) =>
			(next.connections ?? [])
				.filter((edge) => edge.sourceId === parent)
				.sort((x, y) => (x.srcOrd ?? 0) - (y.srcOrd ?? 0))
				.map((edge) => edge.destId);
		expect(children(moveDiagramNode(data(), 'b', -1), 'doc')).toEqual(['b', 'a']);
		expect(children(moveDiagramNodeToIndex(data(), 'a', 1), 'doc')).toEqual(['b', 'a']);
		expect(children(addDiagramNodeAfter(data(), 'New', 'a', options), 'doc')).toEqual([
			'a',
			'{N1}',
			'b',
		]);
		expect(children(promoteDiagramNode(data(), 'b1'), 'doc')).toEqual(['a', 'b', 'b1']);
		expect(children(demoteDiagramNode(data(), 'b'), 'a')).toEqual(['b']);
		const three = addDiagramNodeAfter(data(), 'New', 'b', options);
		expect(children(removeDiagramNode(three, 'b'), 'doc')).toEqual(['a', 'b1', '{N1}']);
	});

	it('places a node by the order on the slide when the point list is in another', () => {
		const listed = data();
		listed.nodes = [listed.nodes[2]!, listed.nodes[1]!, listed.nodes[0]!];
		expect(order(moveDiagramNode(listed, 'a', 1))).toEqual(['b<doc', 'b1<b', 'a<doc']);
		expect(order(moveDiagramNode(listed, 'a', -1))).toEqual(order(listed));
	});

	it.each([
		['add after', (d: Data) => addDiagramNodeAfter(d, 'New', 'a', options)],
		['add before', (d: Data) => addDiagramNodeBefore(d, 'New', 'b', options)],
		['add below', (d: Data) => addDiagramNodeBelow(d, 'a', 'New', options)],
		['add above', (d: Data) => addDiagramNodeAbove(d, 'b', 'New', options)],
		['remove', (d: Data) => removeDiagramNode(d, 'b')],
		['move', (d: Data) => moveDiagramNode(d, 'b', -1)],
		['promote', (d: Data) => promoteDiagramNode(d, 'b1')],
		['demote', (d: Data) => demoteDiagramNode(d, 'b')],
		['text', (d: Data) => setDiagramNodeText(d, 'a', 'Alpha')],
	])('%s keeps shapes an earlier edit marked stale marked, and absent ones absent', (_, edit) => {
		expect(edit({ ...data(), drawingShapes: [] }).drawingShapes).toEqual([]);
		expect(edit({ ...data(), drawingShapes: undefined }).drawingShapes).toBeUndefined();
	});

	it('patches the matching drawing shape text in place', () => {
		const next = setDiagramNodeText(data(), 'a', 'Alpha');
		expect(next.nodes[0]!.text).toBe('Alpha');
		expect(next.drawingShapes).toEqual([{ id: 's', text: 'Alpha' }]);
	});

	it('mints braced GUIDs by default', () => {
		const next = addDiagramNodeAfter(data(), 'x');
		expect(next.nodes.at(-1)!.id).toMatch(
			/^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/,
		);
	});
});

describe('reflowDiagramLayout', () => {
	it('lays content nodes out as views in the bounds', () => {
		const shapes = reflowDiagramLayout(
			{ nodes: data().nodes, resolvedLayoutType: 'list' },
			{ x: 0, y: 0, width: 216, height: 116 },
		);
		expect(shapes?.map((shape) => [shape.id, shape.text, shape.x, shape.width])).toEqual([
			['reflow-list-a', 'A', 8, 200],
			['reflow-list-b', 'B', 8, 200],
			['reflow-list-b1', 'B1', 8, 200],
		]);
		expect(reflowDiagramLayout({ nodes: [] }, { x: 0, y: 0, width: 1, height: 1 })).toBeUndefined();
	});
});
