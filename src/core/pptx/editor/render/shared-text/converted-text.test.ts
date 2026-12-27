/** Convert to SmartArt while somebody else types in the text box: the diagram gets what was typed. */
import { afterEach, describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import type { PptxSmartArtData, TextSegment } from '../../../index';
import { createRoomBaseline } from '../collaboration-reconcile';
import { withTypedText } from './converted-text';
import { leaveAll, meet, type Person, room } from './test-support/shared-people';

afterEach(leaveAll);

const TEXT = 'alpha beta\ngamma\ndelta';

/** What both see once one has converted and the other changed the text at the same moment. */
function result(change: (person: Person) => void): string[] {
	const [ann, bob] = room(TEXT) as [Person, Person];
	ann.convert();
	change(bob);
	meet(ann, bob);
	expect(bob.items).toStrictEqual(ann.items);
	return ann.items;
}
const renamed =
	(from: string, to: string) =>
	(data: PptxSmartArtData): PptxSmartArtData => ({
		...data,
		nodes: data.nodes.map((node) => (node.text === from ? { ...node, text: to } : node)),
	});

describe('typing in a text box that becomes a diagram', () => {
	it.each<[string, (person: Person) => void, string[]]>([
		['a word', (bob) => bob.type(10, ' new'), ['alpha beta new', 'gamma', 'delta']],
		['a word in the middle', (bob) => bob.type(16, ' and'), ['alpha beta', 'gamma and', 'delta']],
		[
			'a paragraph',
			(bob) => bob.publish('alpha beta\nfresh one here\ngamma\ndelta'),
			['alpha beta', 'fresh one here', 'gamma', 'delta'],
		],
		['the first one', (bob) => bob.publish(`zero\n${TEXT}`), ['zero', ...TEXT.split('\n')]],
		[
			'a break',
			(bob) => bob.publish('alpha\nbeta\ngamma\ndelta'),
			'alpha beta gamma delta'.split(' '),
		],
		['a join', (bob) => bob.publish('alpha beta gamma\ndelta'), ['alpha beta gamma', 'delta']],
		['a deletion', (bob) => bob.publish('alpha beta\ndelta'), ['alpha beta', 'delta']],
		['all of it', (bob) => bob.publish(''), TEXT.split('\n')],
	])('takes in %s', (_name, change, items) => {
		expect(result(change)).toStrictEqual(items);
	});

	it('keeps what was done to the diagram since', () => {
		const [ann, bob] = room(TEXT) as [Person, Person];
		ann.convert();
		ann.change(renamed('gamma', 'gamma ray'));
		bob.type(11, 'new ');
		meet(ann, bob);
		expect(ann.items).toStrictEqual(['alpha beta', 'new gamma ray', 'delta']);
		// The next one who writes puts it in the room, and nothing is taken in twice.
		bob.change(renamed('delta', 'last'));
		meet(ann, bob);
		expect(ann.items).toStrictEqual(['alpha beta', 'new gamma ray', 'last']);
	});

	it('keeps both when the same word was changed in the diagram and in the text', () => {
		const [ann, bob] = room(TEXT) as [Person, Person];
		ann.convert();
		ann.change(renamed('gamma', 'omega'));
		bob.type(11, 'sigma', 5);
		meet(ann, bob);
		expect(ann.items).toStrictEqual(['alpha beta', 'sigma', 'omega', 'delta']);
	});

	it('gives the text back with everything typed when the conversion is undone', () => {
		const [ann, bob] = room(TEXT) as [Person, Person];
		const undo = new Y.UndoManager(ann.doc.getArray('pptx:slides'), {
			trackedOrigins: new Set(['pptx-viewer:local-sync']),
		});
		ann.convert();
		bob.type(10, ' new');
		meet(ann, bob);
		undo.undo();
		meet(ann, bob);
		expect([ann.text, bob.text]).toStrictEqual(
			Array.from({ length: 2 }, () => 'alpha beta new\ngamma\ndelta'),
		);
		undo.redo();
		meet(ann, bob);
		expect(bob.items).toStrictEqual(['alpha beta new', 'gamma', 'delta']);
	});

	it('takes text that is not published yet along', () => {
		const [ann, bob] = room(TEXT) as [Person, Person];
		const baseline = createRoomBaseline();
		baseline.take(ann.slides);
		const [draft] = room(TEXT) as [Person];
		draft.publish('alpha beta\nmy words here\ngamma\ndelta');
		bob.convert();
		meet(ann, bob);
		const [slide] = baseline.adopt(ann.slides)(draft.slides);
		const { smartArtData } = slide!.elements[0] as { smartArtData?: PptxSmartArtData };
		expect(smartArtData!.nodes.map(({ text }) => text)).toStrictEqual([
			'alpha beta',
			'my words here',
			'gamma',
			'delta',
		]);
	});
});

it('leaves a diagram alone that somebody else made up', () => {
	const typed = [{ text: 'one', style: {} }] as TextSegment[];
	const nodes = [{ id: 'n', text: 'two' }];
	for (const sourceText of [1, 'text', [null], [{ id: 1, text: 'x' }], Array(301).fill(nodes[0])]) {
		const data = { nodes, sourceText } as unknown as PptxSmartArtData;
		expect(withTypedText(data, typed)).toBe(data);
	}
});

it('shows the diagram of somebody else that has no items at all', () => {
	const [ann, bob] = room(TEXT) as [Person, Person];
	ann.convert();
	ann.change((data) => ({ ...data, nodes: [null] }) as unknown as PptxSmartArtData);
	bob.type(10, ' new');
	meet(ann, bob);
	expect(bob.element.type).toBe('smartArt');
});
