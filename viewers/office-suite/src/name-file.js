import { $, choose, task } from './ui.js';
import { reportSuiteError } from './errors.js';
import { splitFileName } from './document-bar.js';
import { unusedName } from './library-model.js';

/**
 * A name-only commit changes the parent revision without changing any embedded bytes.
 * Move the matching links in the same transaction, including nested spreadsheets. A
 * link to an older, different package must stay stale. No editor is marked clean.
 */
export async function renameSavedFile(doc, name, store, sessions) {
	const children = new Map();
	// Other tabs can open an embedded file while the rename dialog is still open.
	for (const file of await store.listInfo()) {
		if (!file.parent) continue;
		const parent = file.parent.id;
		if (!children.has(parent)) children.set(parent, []);
		children.get(parent).push(file);
	}
	const renamed = { ...doc, name, revision: doc.revision + 1 };
	const changes = [{ document: renamed, expected: doc.revision }];
	const included = new Set([doc.id]);
	for (const { document, expected } of changes) {
		for (const info of children.get(document.id) ?? []) {
			if (included.has(info.id) || info.parent.revision !== expected) continue;
			const child = await store.get(info.id);
			if (
				child?.revision !== info.revision ||
				child.parent?.id !== document.id ||
				child.parent.revision !== expected
			)
				throw new Error('The embedded file changed.');
			included.add(child.id);
			changes.push({
				document: {
					...child,
					revision: child.revision + 1,
					parent: { ...child.parent, revision: document.revision },
				},
				expected: child.revision,
			});
		}
	}
	for (const { document, expected } of changes) {
		const current = sessions.sessions.get(document.id);
		if (
			current &&
			(current.preview ||
				current.incomplete ||
				current.loading ||
				current.doc.revision !== expected)
		)
			throw new Error('The document is no longer ready to rename.');
	}
	await store.commit(changes);
	for (const { document, expected } of changes) {
		const session = sessions.sessions.get(document.id);
		if (session?.doc.revision !== expected) continue;
		session.doc = document;
		if (document.id === doc.id) {
			session.node.setAttribute('aria-label', name);
			session.editor?.rename?.(name);
		}
	}
	return renamed;
}

/**
 * Copy takes a snapshot of open edits without marking the original saved. Only the snapshot
 * bytes and name enter the new document. It has no connection to a parent file or cloud item.
 */
export async function nameFile({
	id,
	copy,
	entry,
	store,
	sessions,
	refresh,
	renderTabs,
	open,
	diskName,
}) {
	const doc = copy ? await sessions.export(id, entry) : await sessions.forRename(id);
	if (!doc) throw new Error('This file is no longer available. Refresh Home to see your files.');
	const [stem, extension] = splitFileName(doc.name);
	const proposed = copy
		? unusedName(await store.listInfo(), stem + ' copy', extension.slice(1))
		: doc.name;
	if ($('dialog').open) return;
	const content = document.createElement('form');
	content.innerHTML =
		'<label>File name<input name="name" required autofocus /></label><button class="primary"></button><p role="alert"></p>';
	const feedback = content.querySelector('[role="alert"]');
	const submit = content.querySelector('button');
	const field = content.querySelector('input');
	field.value = proposed;
	submit.textContent = copy ? 'Create copy' : 'Rename';
	if (copy || doc.cloud || diskName) {
		const note = document.createElement('p');
		note.textContent = copy
			? `A separate file will open in this workspace. It will have its own version history.${diskName ? ` Saving the copy does not change ${diskName} on disk.` : ''}`
			: diskName
				? `This changes the name shown in this workspace only. The file on disk stays ${diskName}, and Save keeps writing to it.`
				: 'This changes the name shown in this workspace only. The connected file keeps its original name.';
		content.prepend(note);
	}
	content.onsubmit = (event) => {
		event.preventDefault();
		if (submit.disabled) return;
		const name = field.value.trim();
		if (
			!name.toLowerCase().endsWith(extension.toLowerCase()) ||
			!name.slice(0, -extension.length).trim()
		) {
			feedback.textContent = `Keep the ${extension} extension.`;
			field.focus();
			return;
		}
		if (name === doc.name && !copy) {
			$('dialog').close();
			return;
		}
		submit.disabled = true;
		feedback.textContent = '';
		task(async () => {
			let next;
			try {
				if (copy) next = await store.create(name, doc.bytes);
				else {
					const current = sessions.sessions.get(id);
					// AutoSave can store a new revision while the dialog is open.
					const rename = () => renameSavedFile(current?.doc ?? doc, name, store, sessions);
					next = current ? await sessions.queue(current, rename) : await rename();
				}
			} catch {
				const message = copy
					? 'Could not create a copy. Check storage and try again.'
					: 'Could not rename the file. Try again, or reopen the file and retry.';
				if (content.isConnected && $('dialog').open) feedback.textContent = message;
				else reportSuiteError(undefined, message);
				return;
			} finally {
				submit.disabled = false;
			}
			const showing = content.isConnected && $('dialog').open;
			if (showing) $('dialog').close();
			renderTabs();
			await refresh().catch(() =>
				reportSuiteError(
					undefined,
					copy
						? 'The copy was saved, but the Home list did not refresh. Reload Office to see it there.'
						: 'The file was renamed, but the Home list did not refresh. Reload Office to see the new name there.',
				),
			);
			if (copy && showing) await open(next.id, undefined, { focus: true });
		});
	};
	choose(copy ? 'Make a copy' : 'Rename file', content);
	field.setSelectionRange(0, proposed.length - extension.length);
}
