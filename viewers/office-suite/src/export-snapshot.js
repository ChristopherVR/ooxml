import { incompleteRefusal, previewRefusal, WorkspaceCopyError } from './errors.js';

const changed = () =>
	new WorkspaceCopyError(
		'A file changed while preparing the copy. Check your files and try again.',
	);
const conflict = (session) =>
	new WorkspaceCopyError(
		session
			? 'This file changed in another window. Download any unsaved edits from the open tab, then reopen the file from Home.'
			: 'This file changed since the list was shown. Try again.',
	);
const embeddedConflict = (cause) =>
	new WorkspaceCopyError(
		'Office could not include an edited embedded file. Download it from its own tab before reopening the parent file.',
		{ cause },
	);

async function readStored(store, id) {
	try {
		return await store.get(id);
	} catch (cause) {
		throw new Error('Office could not read the saved file. Try downloading it again.', { cause });
	}
}

/**
 * Only an open editor can contribute unsaved work. Trace each embedded tab back to the
 * requested document, including closed intermediate files. Ignore unrelated workspaces
 * and older stored attachments that have no open editors.
 */
async function exportTree(workspace, id) {
	const live = new Map(workspace.sessions);
	const members = new Map();
	function member(key) {
		if (!members.has(key))
			members.set(key, { id: key, session: live.get(key), children: new Set() });
		return members.get(key);
	}
	const root = member(id);
	let index;
	for (const { doc } of live.values()) {
		if (!doc.parent || doc.id === id) continue;
		const seen = new Set();
		let child = doc;
		while (child?.parent && !seen.has(child.id)) {
			seen.add(child.id);
			const parentId = child.parent.id;
			if (parentId === id) {
				let parent = root;
				for (const key of [...seen].reverse()) {
					const next = member(key);
					parent.children.add(next);
					parent = next;
				}
				break;
			}
			child = live.get(parentId)?.doc;
			if (!child) {
				index ??= new Map((await workspace.store.listInfo()).map((file) => [file.id, file]));
				child = index.get(parentId);
			}
		}
	}
	return { root, members: [...members.values()] };
}

async function writeCopy(session, savedName) {
	const bytes = await session.editor.save({ copy: true });
	const copyOnly =
		session.editor.requiresMacroCopy?.(bytes) ||
		session.editor.requiresSignatureCopy?.() ||
		session.editor.requiresRecoveryCopy?.() ||
		session.editor.requiresConversionCopy?.();
	let name = await savedName(session, bytes);
	if (copyOnly && name.toLowerCase() === session.doc.name.toLowerCase())
		name = name.replace(/(\.[^./\\]+)$/, '-copy$1');
	return { ...session.doc, name, bytes };
}

/** Place a child only into the exact part it was opened from, never into a changed chart. */
async function replace(parent, child, original) {
	const link = child.parent;
	if (link?.id !== parent.id || link.revision !== parent.revision || child.name !== original.name)
		throw embeddedConflict();
	try {
		const { readEmbeddedPackage, replaceEmbeddedPackage, sameBytes } =
			await import('ooxml-core/opc');
		const part = await readEmbeddedPackage(parent.bytes, link.path);
		if (!sameBytes(part.bytes, original.bytes)) throw embeddedConflict();
		const bytes = await replaceEmbeddedPackage(parent.bytes, link.path, child.bytes);
		if (parent.kind === 'vsdx') {
			const { assertVisioPackageFits } = await import('ooxml-core/visio');
			await assertVisioPackageFits(bytes);
		}
		return { ...parent, bytes };
	} catch (cause) {
		throw embeddedConflict(cause);
	}
}

function check(session, embedded) {
	if (embedded && session.preview)
		throw new WorkspaceCopyError(
			'Apply or discard suggested changes in the embedded file before downloading its parent.',
		);
	if (embedded && session.incomplete)
		throw new WorkspaceCopyError(
			'An embedded presentation did not finish loading. Reopen it before downloading its parent.',
		);
	if (session.preview) throw previewRefusal(session.doc.name);
	if (session.incomplete) throw incompleteRefusal(session.doc.name);
	if (session.closed || session.loading) throw changed();
}

/**
 * Preserve original bytes for a clean library item. Compose edits from open descendants
 * in memory, deepest first. No document or version history is written by an export.
 */
export async function exportSnapshot(workspace, id, entry, savedName) {
	let unlock;
	try {
		const { root, members } = await exportTree(workspace, id);
		for (const { session } of members) {
			await session?.ready;
			await session?.pending;
		}
		unlock = workspace.lock(members.map((file) => file.id));
		for (const member of members) {
			const { session } = member;
			if (workspace.sessions.get(member.id) !== session) throw changed();
			if (!session) continue;
			check(session, member !== root);
			await session.object?.store();
			await session.editor.flush?.();
			await session.settle?.();
			check(session, member !== root);
			member.version = session.version;
			member.original = session.doc;
		}
		async function compose(member) {
			const { session } = member;
			const children = [];
			for (const child of member.children) {
				const copy = await compose(child);
				if (copy) children.push({ copy, original: child.original });
			}
			const edited =
				session && (workspace.isEdited(member.id) || session.editor.requiresRecoveryCopy?.());
			if (member !== root && !edited && !children.length) return;
			// A clean tab may still show a previous revision. The library item is authoritative.
			const library = member === root && entry;
			const source =
				library || !session ? await readStored(workspace.store, member.id) : session.doc;
			if (!source || source.id !== member.id) throw changed();
			if (
				library &&
				(entry.id !== source.id ||
					entry.revision !== source.revision ||
					(edited && source.revision !== session.doc.revision))
			)
				throw conflict(session);
			member.original ??= source;
			let output =
				edited || (session && member === root && !library)
					? await writeCopy(session, savedName)
					: source;
			for (const child of children) output = await replace(output, child.copy, child.original);
			return output;
		}
		const result = await compose(root);
		for (const { id, session, original, version } of members) {
			if (workspace.sessions.get(id) !== session) throw changed();
			if (!session) continue;
			check(session, id !== root.id);
			if (session.doc !== original || session.version !== version) throw changed();
		}
		return result;
	} catch (cause) {
		if (cause?.name !== 'AbortError') throw cause;
		throw new Error('Office could not prepare a copy to download. Try downloading it again.', {
			cause,
		});
	} finally {
		unlock?.();
	}
}
