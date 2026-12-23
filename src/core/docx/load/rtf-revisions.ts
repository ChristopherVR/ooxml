// Tracked changes of RTF text: the controls that mark it (`\revised`, `\deleted`, the authors of
// `\revtbl` and their DTTM dates), and the sides of a move, which are read as a deletion and an
// insertion.
import { decodeDttm } from '@christophervr/ole2/doc-notes';
import type { TextRun } from '../model';
import { rtfLabel, subgroups } from './rtf-format';
import { destination, type RtfControl, type RtfGroup } from './rtf-syntax';

export interface RtfRevisionState {
	inserted?: boolean;
	deleted?: boolean;
	insertAuthor?: number;
	deleteAuthor?: number;
	insertDate?: number;
	deleteDate?: number;
}

const CONTROLS = new Map<string, [side: 'insert' | 'delete', part: 'on' | 'Author' | 'Date']>([
	['revised', ['insert', 'on']],
	['revauth', ['insert', 'Author']],
	['revdttm', ['insert', 'Date']],
	['mvt', ['insert', 'on']],
	['deleted', ['delete', 'on']],
	['revauthdel', ['delete', 'Author']],
	['revdttmdel', ['delete', 'Date']],
	['mvf', ['delete', 'on']],
]);

export class RtfRevisions {
	private readonly authors: string[] = [];
	private count = 0;

	constructor(root: RtfGroup, decode: (raw: string) => string) {
		const table = subgroups(root).find((group) => destination(group) === 'revtbl');
		for (const group of table ? subgroups(table) : [])
			this.authors.push(rtfLabel(group, decode).replace(/;\s*$/u, '').trim());
	}

	/** The state after `item`, or undefined when it is not about tracked changes. */
	read({ word, value }: RtfControl, state: RtfRevisionState = {}): RtfRevisionState | undefined {
		if (word === 'mvauth' || word === 'mvdate') {
			const part = word === 'mvauth' ? 'Author' : 'Date';
			return value === undefined
				? state
				: { ...state, [`insert${part}`]: value, [`delete${part}`]: value };
		}
		const [side, part] = CONTROLS.get(word) ?? [];
		if (!side) return undefined;
		if (part === 'on')
			return { ...state, [side === 'insert' ? 'inserted' : 'deleted']: value !== 0 };
		return value === undefined ? state : { ...state, [`${side}${part}`]: value };
	}

	/** The identity, author and date of a formatting change. */
	by({ author, date }: { author?: number; date?: number }) {
		const time = decodeDttm(date ?? 0);
		return {
			id: String(++this.count),
			author: this.authors[author ?? 0] || 'Unknown',
			...(time && { date: time }),
		};
	}

	/** The change of text in `state`. Deleted text that was itself inserted is a deletion. */
	of(state: RtfRevisionState | undefined): NonNullable<TextRun['revision']> | undefined {
		if (!state?.inserted && !state?.deleted) return undefined;
		const side = state.deleted ? 'delete' : 'insert';
		const author = state[`${side}Author`];
		const date = state[`${side}Date`];
		return {
			kind: side,
			...this.by({ ...(author !== undefined && { author }), ...(date !== undefined && { date }) }),
		};
	}
}
