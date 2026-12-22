import type { VisioPackage } from './package';
import { fail, type VisioPackageLimits } from './package-common';
import { visioXml } from './parts';
import { attribute, children } from './sheet';
import { openRelatedPart, writeRelatedPart, type RelatedPartKind } from './edit-related-part';
import {
	VISIO_COMMENT_LIMIT,
	VISIO_COMMENTS_CONTENT_TYPE,
	VISIO_COMMENTS_RELATIONSHIP,
	visioCommentId,
} from './comments';
import type { VisioCommentEdit } from './edit-comment-commands';
import type { EditVsdxResult } from './edit';

function list(root: Element, name: string): Element {
	const existing = children(root, name)[0];
	if (existing) return existing;
	const node = root.ownerDocument!.createElementNS(root.namespaceURI, name);
	// AuthorList precedes CommentList in the schema.
	root.insertBefore(
		node,
		name === 'AuthorList' ? (children(root, 'CommentList')[0] ?? null) : null,
	);
	return node;
}
const nextId = (nodes: readonly Element[], name: string): string => {
	let largest = -1;
	for (const node of nodes) {
		const value = attribute(node, name);
		if (value && /^(0|[1-9]\d{0,9})$/.test(value)) largest = Math.max(largest, Number(value));
	}
	if (largest >= 0xffffffff) fail('LIMIT_COMMENTS', 'No comment IDs remain available.');
	return String(largest + 1);
};

export const COMMENTS: RelatedPartKind = {
	name: 'comments',
	root: 'Comments',
	empty: '<AuthorList/><CommentList/>',
	contentType: VISIO_COMMENTS_CONTENT_TYPE,
	relationship: VISIO_COMMENTS_RELATIONSHIP,
	label: 'comments',
};

async function shapeExists(pkg: VisioPackage, path: string, shapeId: string): Promise<boolean> {
	const root = await visioXml(pkg, path, 'PageContents');
	return Array.from(root.getElementsByTagNameNS(root.namespaceURI, 'Shape')).some(
		(shape) => attribute(shape, 'ID') === shapeId,
	);
}

/** Add, edit and delete review comments as one transaction on the comments part. */
export async function editVsdxComments(
	pkg: VisioPackage,
	parts: Map<string, Uint8Array>,
	pages: ReadonlyMap<string, string>,
	edits: readonly VisioCommentEdit[],
	limits: VisioPackageLimits,
	maxOutput: number,
	deadline: number,
	check: () => void,
): Promise<EditVsdxResult> {
	const context = { pkg, parts, limits, maxOutput, deadline, check };
	const part = await openRelatedPart(context, COMMENTS);
	const { root } = part;
	const authors = list(root, 'AuthorList');
	const comments = list(root, 'CommentList');
	// Resolve every target before any change: positional IDs must not shift mid-transaction.
	const byId = new Map(
		children(comments, 'CommentEntry').map((entry, index) => [visioCommentId(entry, index), entry]),
	);
	const removed = new Set<Element>();
	for (const edit of edits) {
		check();
		const page = pages.get(edit.pageId);
		if (!page) fail('EDIT_TARGET_NOT_FOUND', 'Comment page does not exist.');
		if (edit.type === 'add-comment') {
			if (edit.shapeId !== undefined && !(await shapeExists(pkg, page!, edit.shapeId)))
				fail('EDIT_TARGET_NOT_FOUND', 'Comment shape does not exist on the page.');
			if (children(comments, 'CommentEntry').length >= VISIO_COMMENT_LIMIT)
				fail('LIMIT_COMMENTS', `A drawing keeps at most ${VISIO_COMMENT_LIMIT} comments.`);
			const entries = children(authors, 'AuthorEntry');
			let author = entries.find(
				(node) =>
					attribute(node, 'Name') === edit.author &&
					(attribute(node, 'Initials') ?? '') === (edit.initials ?? ''),
			);
			if (!author) {
				author = root.ownerDocument!.createElementNS(root.namespaceURI, 'AuthorEntry');
				author.setAttribute('ID', nextId(entries, 'ID'));
				author.setAttribute('Name', edit.author);
				if (edit.initials) author.setAttribute('Initials', edit.initials);
				authors.appendChild(author);
			}
			const entry = root.ownerDocument!.createElementNS(root.namespaceURI, 'CommentEntry');
			entry.setAttribute('AuthorID', attribute(author, 'ID')!);
			entry.setAttribute('PageID', edit.pageId);
			if (edit.shapeId !== undefined) entry.setAttribute('ShapeID', edit.shapeId);
			entry.setAttribute('Date', edit.date);
			entry.setAttribute('CommentID', nextId(children(comments, 'CommentEntry'), 'CommentID'));
			entry.textContent = edit.text;
			comments.appendChild(entry);
			continue;
		}
		const entry = byId.get(edit.commentId);
		if (!entry || removed.has(entry) || attribute(entry, 'PageID') !== edit.pageId)
			fail('EDIT_TARGET_NOT_FOUND', 'Comment does not exist on the page.');
		if (edit.type === 'delete-comment') {
			entry!.parentNode!.removeChild(entry!);
			removed.add(entry!);
			continue;
		}
		if (edit.text !== undefined) {
			entry!.textContent = edit.text;
			entry!.setAttribute('EditDate', edit.date);
		}
		if (edit.done !== undefined) entry!.setAttribute('Done', edit.done ? '1' : '0');
	}
	return writeRelatedPart(context, COMMENTS, part, [
		{
			code: 'edit-comments',
			message:
				'Review comments were written to the comments part. Visio threads are flat; native reopen fidelity is limited to tested cases.',
		},
	]);
}
