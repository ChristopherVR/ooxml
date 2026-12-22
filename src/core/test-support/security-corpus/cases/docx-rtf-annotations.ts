import { loadDocument } from '../../../docx/load';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		// Names that are never ended, ends without a start and authors that do not exist.
		name: 'RTF bookmarks and tracked changes without partners cost time in proportion',
		limits: { ms: 10_000, heapMb: 512 },
		async run() {
			const marks = Array.from(
				{ length: 10_000 },
				(_, i) => `{\\*\\bkmkstart s${i}}{\\*\\bkmkend e${i}}{\\revised\\revauth999999 x}`,
			).join('');
			const bytes = new TextEncoder().encode(`{\\rtf1\\ansi ${marks}\\par}`);
			const { model } = await loadDocument(bytes);
			const paragraph = model.blocks[0];
			if (paragraph?.type !== 'paragraph') return undefined;
			const authors = new Set(paragraph.runs.flatMap((run) => run.revision?.author ?? []));
			return { bookmarks: paragraph.bookmarks ?? [], authors: [...authors] };
		},
		expected: { bookmarks: [], authors: ['Unknown'] },
	},
];
