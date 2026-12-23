import { Schema } from 'prosemirror-model';
import * as Y from 'yjs';
import type { CollabSession } from '../../../collab';
import { WordYjsCollaboration } from '../../../docx/ui/yjs-collaboration';
import { sameJson } from '../../../docx/ui/run-compare';
import type { SecurityCase } from '../case';

const schema = new Schema({
	nodes: {
		doc: {
			content: 'paragraph+',
			attrs: {
				pageColor: { default: null },
				sections: { default: null },
				commentThreads: { default: null },
			},
		},
		paragraph: { content: 'text*' },
		text: {},
	},
});

export const cases: readonly SecurityCase[] = [
	{
		// `JSON.stringify` throws for a BigInt, which the updates of a room can carry: whoever joined
		// was left with half a session, and could neither leave it nor open another document.
		name: 'a value JSON cannot hold is left out of a shared Word document and stops nobody',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			const doc = new Y.Doc();
			const session = {
				doc,
				synced: true,
				clientId: doc.clientID,
				canWrite: () => true,
			} as unknown as CollabSession;
			const initial = schema.node('doc', null, schema.node('paragraph', null, schema.text('one')));
			const options = { documentId: 'source', initializeIfEmpty: true };
			const creator = new WordYjsCollaboration(session, initial, options);
			doc.getMap('docx:attributes').set('pageColor', 5n);
			doc.getMap('docx:attributes').set('sections', { deep: [5n] });
			const comment = { id: '1', author: 'Eve', text: 'x', unknown: 5n };
			doc.getMap('docx:comments').set('1', comment);
			doc.getMap('docx:comments:resolved').set('1', 5n);
			const joined = new WordYjsCollaboration(session, initial, options);
			const { attrs, textContent } = joined.state(schema).doc;
			const seen = JSON.stringify([attrs, textContent, joined.comments.all()]);
			joined.destroy();
			creator.destroy();
			return { seen, same: sameJson(comment, { ...comment, unknown: 5 }) };
		},
		expected: {
			seen: '[{"pageColor":null,"sections":null,"commentThreads":null},"one",[{"id":"1","author":"Eve","text":"x","resolved":false}]]',
			same: false,
		},
	},
];
