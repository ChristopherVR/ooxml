import JSZip from 'jszip';
import { withGlossaryLists } from '../../../docx/glossary-lists';
import type { Block } from '../../../docx/model';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'the folder of a glossary part with a very long name is found in one pass',
		limits: { ms: 3_000, heapMb: 128 },
		run: async () => {
			const list: Block = {
				id: 'p',
				type: 'paragraph',
				runs: [],
				numbering: { numId: 1, level: 0 },
			};
			const part = `${'.'.repeat(400_000)}/document.xml`;
			const [blocks] = await withGlossaryLists(new JSZip(), part, [[list]], undefined);
			return blocks!.length;
		},
		expected: 1,
	},
];
