import { nestedPreviewDom } from '../../../../ui/src/docx/nested-preview-dom';
import type { SecurityCase } from '../case';

// ProseMirror reads an array as an element and an object as attributes, so a cell's text that a
// co-author sent as either was drawn as markup of their choice.
export const cases: readonly SecurityCase[] = [
	{
		name: 'a cell of a nested table preview from a co-author is drawn as text only',
		limits: { ms: 1000, heapMb: 64 },
		run() {
			const cells = [
				{ text: 'a' },
				{ text: ['p', { title: 'x' }] },
				{ text: { title: 'x' } },
				null,
			];
			return [JSON.stringify([cells]), '5', '[null]'].map((rows) =>
				JSON.stringify((nestedPreviewDom(rows) as readonly unknown[])[2]),
			);
		},
		expected: [
			'["tbody",["tr",["td","a"],["td",""],["td",""],["td",""]]]',
			'["tbody"]',
			'["tbody"]',
		],
	},
];
