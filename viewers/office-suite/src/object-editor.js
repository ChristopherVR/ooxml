/**
 * An Office file embedded in a document, open for editing over that document in its tab. Its editor
 * is the suite's own for the format; what it saves goes into the document as one undo step
 * (`update` of the `openEmbeddedDocument` command), never into the library. Loaded with the first
 * object that is opened.
 */
import { reportSuiteError } from './errors.js';
import { displayLanguage, onSettings } from './settings.js';
import { choose, download } from './ui.js';

/** An object in an object in an object: deeper ones can still be opened as documents of their own. */
const MAX_DEPTH = 3;

/** Why the editor's result cannot be the object: it would lose what the file held. */
function requireWritable(editor, bytes, name) {
	if (
		editor.requiresRecoveryCopy?.() ||
		editor.requiresConversionCopy?.() ||
		editor.requiresSignatureCopy?.() ||
		editor.requiresMacroCopy?.(bytes)
	)
		throw new Error(
			`${name} cannot be stored with these edits without losing part of it. Save a copy to keep them.`,
		);
}

/** Whether edits that are not in the document yet may be thrown away. */
function confirmDiscard(name, parentName) {
	return new Promise((resolve) => {
		const content = document.createElement('div');
		const text = document.createElement('p');
		text.textContent = `Your last edits of ${name} are not in ${parentName} yet.`;
		const discard = document.createElement('button');
		discard.type = 'button';
		discard.textContent = 'Close without saving';
		const stay = document.createElement('button');
		stay.type = 'button';
		stay.className = 'primary';
		stay.textContent = 'Go back';
		content.append(text, discard, ' ', stay);
		const dialog = choose('Close without saving?', content);
		let confirmed = false;
		discard.addEventListener('click', () => {
			confirmed = true;
			dialog.close();
		});
		stay.addEventListener('click', () => dialog.close());
		dialog.addEventListener('close', () => resolve(confirmed), { once: true });
	});
}

/**
 * Opens the object `detail` in `parent`, a session or another object: both have the `node` and
 * `editor` of their document, and as `object` the one that is open over it. `changed` runs when the
 * object has edits that are not in its document yet, and when they are stored; `moved` when the
 * selection or the undo history changes, for Simple view's bar; `command` gets the file commands
 * that are not about the object. `shell` is what the page has loaded already: with imports of it
 * here the first screen would list more chunks.
 */
async function openObject(parent, detail, { changed, moved, command, shell }) {
	const [mountEditor, focusPlace, returnFocus] = shell;
	const depth = (parent.depth ?? 0) + 1;
	if (parent.object) throw new Error(`Close ${parent.object.name} first.`);
	if (depth > MAX_DEPTH)
		throw new Error('Objects are nested too deeply here. Save a copy of this one to edit it.');
	const { fileName: name, bytes, update } = detail;
	const parentName = parent.doc?.name ?? parent.name;
	// Every name comes with the extension of its format.
	const format = name.slice(name.lastIndexOf('.') + 1).toLowerCase();
	const place = focusPlace(parent.node);
	const covered = [...parent.node.children].filter((child) => !child.inert);
	const node = document.createElement('section');
	node.className = 'object-editor';
	node.tabIndex = -1;
	node.setAttribute('aria-label', `${name} in ${parentName}`);
	const bar = document.createElement('div');
	bar.className = 'object-bar';
	bar.lang = 'en';
	const title = document.createElement('strong');
	title.textContent = `${name} in ${parentName}`;
	const host = document.createElement('section');
	host.className = 'document-host';
	host.setAttribute('aria-label', name);
	Object.assign(host, displayLanguage());
	const loader = document.createElement('div');
	loader.className = 'document-loading';
	loader.setAttribute('role', 'status');
	loader.textContent = `Opening ${name}…`;
	host.append(loader);
	const stage = document.createElement('div');
	stage.className = 'object-stage';
	stage.append(host);
	node.append(bar, stage);
	// What this editor asks for is handled here: the document below must not do it as well, such as
	// Save As, which Word completes itself when nobody takes it.
	node.addEventListener('file-command', (event) => event.stopPropagation());
	const stopSettings = onSettings((_settings, keys) => {
		if (keys.includes('locale')) Object.assign(host, displayLanguage());
	});

	let editor;
	let version = 0;
	let stored = 0;
	/** What the user last stored; `recovering` while the document has later edits from AutoRecover. */
	let kept = bytes;
	let recovering = false;
	let pending = Promise.resolve();
	const object = {
		name,
		node: host,
		depth,
		edited: () => version !== stored || recovering || Boolean(object.object?.edited()),
		/**
		 * Stores the edits, when there are any, in the document. `recover` is for AutoRecover, whose
		 * copies are of the document: the edits stay unsaved, and closing without saving undoes them.
		 */
		store({ recover = false } = {}) {
			const result = pending.then(async () => {
				await object.object?.store({ recover });
				if (!editor) return;
				if (!recover) await editor.flush?.();
				if (version === stored && (recover || !recovering)) return;
				const at = version;
				const saved = await editor.save();
				requireWritable(editor, saved, name);
				await update(saved);
				stored = at;
				recovering = recover;
				if (!recover) {
					kept = saved;
					if (version === at) editor.clean?.(name, saved);
				}
				changed();
			});
			pending = result.catch(() => {});
			return result;
		},
		dispose() {
			object.object?.dispose();
			if (parent.object === object) parent.object = undefined;
			editor?.dispose();
			editor = undefined;
			object.editor = undefined;
			stopSettings();
			node.remove();
			for (const child of covered) child.inert = false;
		},
	};
	const close = () => {
		object.dispose();
		changed();
		// Excel goes back to its cells, the others to where the user was.
		if (parent.editor?.focus) parent.editor.focus();
		if (place && !parent.node.contains(document.activeElement)) returnFocus(parent.node, place);
	};
	const run = (work) =>
		void Promise.resolve()
			.then(work)
			.catch((error) => reportSuiteError(error));
	const button = (label, action, primary) => {
		const element = document.createElement('button');
		element.type = 'button';
		element.textContent = label;
		if (primary) element.className = 'primary';
		element.addEventListener('click', () => run(action));
		bar.append(element);
	};
	bar.append(title);
	button('Save a copy', async () => {
		await editor?.flush?.();
		if (editor) download({ name, bytes: await editor.save({ copy: true }) });
	});
	button('Close without saving', async () => {
		// What is still being typed in a cell counts too.
		await editor?.flush?.().catch(() => {});
		if (object.edited()) {
			if (!(await confirmDiscard(name, parentName))) return;
			await pending;
			// When the object is gone from the document, so is what AutoRecover stored there.
			if (recovering) await update(kept).catch(() => {});
		}
		close();
	});
	button(
		`Save and return to ${parentName}`,
		async () => {
			await object.store();
			close();
		},
		true,
	);

	parent.object = object;
	for (const child of covered) child.inert = true;
	parent.node.append(node);
	// A long presentation shows before all of it is there; an edit made then would not be known.
	host.inert = true;
	try {
		const mounted = await mountEditor(
			host,
			{ name, bytes, kind: format },
			() => {
				if (!editor) return;
				const known = object.edited();
				version++;
				// Undo and redo change what the bar shows too.
				(known ? moved : changed)();
			},
			async (kind, request) => {
				try {
					if (kind === 'close') return await object.store().then(close);
					if (kind === 'new')
						throw new Error(`Save and return to ${parentName} before you start a new file.`);
					if (kind === 'share')
						throw new Error(`Share ${parentName} to share this object with it.`);
					if (kind === 'openEmbeddedDocument' && request.update)
						return await openObject(object, request, { changed, moved, command, shell });
				} catch (error) {
					reportSuiteError(error);
					throw error;
				}
				return command(kind, request);
			},
			() => editor && moved(),
			{
				readRecovery: async () => undefined,
				writeRecovery: () => object.store({ recover: true }),
				clearRecovery: async () => {},
			},
		);
		if (parent.object !== object) {
			mounted.dispose();
			return;
		}
		editor = mounted;
		object.editor = mounted;
		loader.remove();
		host.inert = false;
		moved();
		mounted.focus?.();
		// WebKit can still treat the worksheet's shadow tree as inert until layout.
		// Retry synchronously before a keystroke can go to the covered document.
		if (format === 'xlsx' && !node.contains(document.activeElement)) {
			host.getBoundingClientRect();
			mounted.focus?.();
		}
		// Word's place is the caret, so typing goes on at once, as in Office.
		if (!node.contains(document.activeElement)) mounted.keep?.()(true);
		// An editor without a place of its own for the keyboard: Tab goes on from the bar.
		if (!node.contains(document.activeElement)) node.focus({ preventScroll: true });
	} catch (error) {
		if (parent.object === object) close();
		throw error;
	}
}

/** Opens the object `detail` over the document of `session`, which stores it when it is saved. */
export function openObjectIn(sessions, session, detail, ...shell) {
	return openObject(session, detail, {
		changed: () => sessions.update(),
		moved: () => sessions.moved?.(),
		command: (name, more) => sessions.command(name, session.doc.id, more),
		shell,
	});
}
