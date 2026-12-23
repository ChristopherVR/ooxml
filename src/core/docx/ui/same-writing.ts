// Whether two documents say the same and look the same, asked when one took the place of the other.
// What only tells the pieces of one document apart, such as the ids of its paragraphs, is not
// compared, and lists are the same when their levels are, whatever numbers they have.
import type { Node } from 'prosemirror-model';
import type { Comment } from '../model';
import { usualLayout } from './section-part-data';
import { LOCAL_DOCUMENT_ATTRIBUTES } from './yjs-document-attributes';

/** What an editor shows of a document. */
export interface WordWriting {
	readonly doc: Node;
	readonly comments: readonly Comment[];
	/** The levels of the list `numId`. */
	list(numId: number): unknown;
}

const NOT_COMPARED: ReadonlySet<string> = new Set([
	// Not in a room: who joins one keeps their own.
	...LOCAL_DOCUMENT_ATTRIBUTES,
	// Compared apart.
	'sections',
	'sectionParts',
	'id',
	'parentId',
	// Worked out from the list and the paragraphs before.
	'listLabelText',
	'listSuffix',
	'listIndentLeftTwips',
	'listHangingTwips',
	'listFirstLineTwips',
]);

const isNothing = (value: unknown): boolean =>
	value === undefined || value === null || value === false;

/** What `text` holds as JSON, which can be written in more than one way. */
function parsed(text: string): object | undefined {
	if (!/^[[{]/.test(text)) return undefined;
	try {
		return JSON.parse(text) as object;
	} catch {
		return undefined;
	}
}

/** The headers and footers of the sections, if there is any. */
function headersOf(text: unknown): object | undefined {
	const sections = typeof text === 'string' ? parsed(text) : undefined;
	const isSet = (section: object | null) =>
		Object.entries(section ?? {}).some(
			([name, value]) => name !== 'endsAtBlockId' && !isNothing(value),
		);
	return Array.isArray(sections) && sections.some(isSet) ? sections : undefined;
}

/** Throws for documents that are nested too deep to be compared. */
export function sameWriting(mine: WordWriting, theirs: WordWriting): boolean {
	/** The lists found so far to be the same one, by the number in either document. */
	const [there, here] = [new Map<number, number>(), new Map<number, number>()];

	const sameList = (a: number, b: number): boolean => {
		if (there.has(a) || here.has(b)) return there.get(a) === b && here.get(b) === a;
		// Zero is no list.
		if (a === 0 || b === 0) return a === b;
		if (!same('', mine.list(a), theirs.list(b))) return false;
		there.set(a, b);
		here.set(b, a);
		return true;
	};
	const same = (name: string, a: unknown, b: unknown): boolean => {
		if (NOT_COMPARED.has(name)) return true;
		if (name === 'numId' && typeof a === 'number' && typeof b === 'number') return sameList(a, b);
		if (Object.is(a, b)) return true;
		if (isNothing(a) || isNothing(b)) return isNothing(a) && isNothing(b);
		if (typeof a === 'string' && typeof b === 'string') {
			const [x, y] = name === 'text' ? [] : [parsed(a), parsed(b)];
			return !!x && !!y && same('', x, y);
		}
		if (typeof a !== 'object' || typeof b !== 'object') return false;
		if (Array.isArray(a) || Array.isArray(b))
			return (
				Array.isArray(a) &&
				Array.isArray(b) &&
				a.length === b.length &&
				a.every((item, index) => same('', item, b[index]))
			);
		const [x, y] = [a, b] as Record<string, unknown>[] as [
			Record<string, unknown>,
			Record<string, unknown>,
		];
		return (
			Object.keys(x).every((key) => same(key, x[key], y[key])) &&
			Object.keys(y).every((key) => key in x || same(key, undefined, y[key]))
		);
	};

	const parts = ({ doc, comments }: WordWriting) => [
		// A document without a page setup has the usual one.
		doc.attrs.sections ?? usualLayout(doc),
		headersOf(doc.attrs.sectionParts),
		doc.toJSON(),
		[...comments].sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0)),
	];
	return same('', parts(mine), parts(theirs));
}
