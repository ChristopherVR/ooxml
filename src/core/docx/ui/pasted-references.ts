// What pasted text names by an id or number of the document it was copied from: notes, comments,
// styles and lists. Any of them can be another one's here, or nobody's, so each is asked about.
import { Fragment, Mark, Slice, type Node } from 'prosemirror-model';
import type { StyleCatalogs } from '../edit-styles';
import { inlineRunProperties, propertiesOf } from './inline-run-properties';

export interface PastedReferences {
	/** What a note reference becomes: one to a note of the document, text, or nothing. */
	note(reference: Node): Node | undefined;
	/** The document's comment for a copied one; undefined leaves the text without it. */
	comment(id: string): string | undefined;
	style?(kind: 'paragraph' | 'character', id: string): string | undefined;
	list?(numId: number): number | undefined;
	/** The id of a tracked change in the text: two with one id would be accepted together. */
	revision?(id: string): string;
	/** Text that is deleted as a tracked change is only struck. */
	struck?: true;
}

/** The tracked changes that the properties of a run can hold. */
const REVISIONS = ['revision', 'formatRevision', 'insertion'] as const;

/** The number or mark of a note reference as text, where the note itself cannot come along. */
export function noteReferenceText(reference: Node): Node | undefined {
	const { schema } = reference.type;
	const text = reference.type.spec.leafText?.(reference);
	if (!text) return undefined;
	const verticalAlign = inlineRunProperties(reference).verticalAlign ?? 'superscript';
	const raised = schema.marks.verticalAlign?.create({ value: verticalAlign });
	return schema.text(text, raised ? raised.addToSet(reference.marks) : reference.marks);
}

const inList = (numId: number | undefined, ilvl: unknown) =>
	numId === undefined ? { numId: null, ilvl: null } : { numId, ilvl };

/** `slice` with everything it names as `references` has it. */
export function withReferences(slice: Slice, references: PastedReferences): Slice {
	const { style, list, revision } = references;
	const revised = (properties: Record<string, unknown>) => {
		if (!revision || !REVISIONS.some((key) => properties[key])) return properties;
		const next = { ...properties };
		for (const key of REVISIONS) {
			const change = next[key] as { id?: unknown } | undefined;
			if (change?.id) next[key] = { ...change, id: revision(String(change.id)) };
		}
		return next;
	};
	const comments = (ids: unknown): string[] =>
		Array.isArray(ids) ? ids.flatMap((id) => references.comment(String(id)) ?? []) : [];
	const marksOf = (marks: readonly Mark[]) => {
		const next = marks.flatMap((mark) => {
			if (references.struck && mark.type.name === 'deletion') {
				const { strike } = mark.type.schema.marks;
				return strike && !strike.isInSet(marks) ? [strike.create()] : [];
			}
			if (mark.attrs.ids) {
				const ids = comments(mark.attrs.ids);
				return ids.length ? [mark.type.create({ ids })] : [];
			}
			if (revision && /^(?:insertion|deletion)$/.test(mark.type.name))
				return [mark.type.create({ ...mark.attrs, id: revision(String(mark.attrs.id)) })];
			if (mark.attrs.props)
				return [mark.type.create({ ...mark.attrs, props: revised(mark.attrs.props) })];
			if (!style || mark.type.name !== 'characterStyle') return [mark];
			const id = style('character', String(mark.attrs.id));
			return id ? [mark.type.create({ ...mark.attrs, id })] : [];
		});
		return references.struck ? Mark.setFrom(next) : next;
	};
	/** The attributes of `node`: the formatting of an inline object, or the look of a paragraph. */
	const attrsOf = ({ type, attrs }: Node) => {
		if (type.name === 'paragraph')
			return {
				...attrs,
				...(attrs.style && style ? { style: style('paragraph', String(attrs.style)) ?? '' } : {}),
				...(attrs.numId && list ? inList(list(attrs.numId), attrs.ilvl) : {}),
			};
		if (
			typeof attrs.format !== 'string' ||
			!/"(?:commentIds|style|\w*[rR]evision|insertion)"/.test(attrs.format)
		)
			return attrs;
		const { commentIds, style: styleId, ...format } = propertiesOf(attrs.format);
		const ids = comments(commentIds);
		const id = style && typeof styleId === 'string' ? style('character', styleId) : styleId;
		const next = {
			...revised(format),
			...(ids.length && { commentIds: ids }),
			...(id ? { style: id } : {}),
		};
		return { ...attrs, format: Object.keys(next).length ? JSON.stringify(next) : null };
	};
	const read = (fragment: Fragment): Fragment => {
		const nodes: Node[] = [];
		fragment.forEach((each) => {
			const node = each.type.name === 'noteReference' ? references.note(each) : each;
			if (!node) return;
			if (node.isText) nodes.push(node.mark(marksOf(node.marks)));
			else if (node.type.name !== 'commentPoint')
				nodes.push(node.type.create(attrsOf(node), read(node.content), marksOf(node.marks)));
			else {
				const id = references.comment(node.attrs.id);
				if (id) nodes.push(node.type.create({ id }));
			}
		});
		return Fragment.fromArray(nodes);
	};
	return new Slice(read(slice.content), slice.openStart, slice.openEnd);
}

/**
 * `slice` as text that nobody here knows the source of: a note reference that `isKnown` does not
 * take is its number, a comment is none, and a style is one of `catalogs`. An id on the clipboard
 * can be anyone's. The tracked changes get ids of their own from `revision`, and text that would be
 * hidden as deleted, in the name of anyone, is struck.
 */
export function withoutReferences(
	slice: Slice,
	{ paragraphStyles, characterStyles }: StyleCatalogs,
	isKnown: (reference: Node) => boolean,
	revision?: (id: string) => string,
): Slice {
	const styles = {
		paragraph: paragraphStyles?.styles ?? {},
		character: characterStyles?.styles ?? {},
	};
	return withReferences(slice, {
		note: (node) => (isKnown(node) ? node : noteReferenceText(node)),
		comment: () => undefined,
		style: (kind, id) => (Object.hasOwn(styles[kind], id) ? id : undefined),
		...(revision && { revision }),
		struck: true,
	});
}
