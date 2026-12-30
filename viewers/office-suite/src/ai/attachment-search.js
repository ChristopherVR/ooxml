import { $, badge, choose, escape, task } from '../ui.js';
import { createContentSearch } from '../content-search.js';
import { incompleteSearch, searchProgress } from '../library-model.js';
import { passageLine } from '../saved-preview.js';

/** The response has file ids and revisions from gatherContext. Never use names to find a replacement. */
export function attachedCopies(refs, files) {
	const library = new Map(files.map((f) => [f.id, f]));
	const scope = [],
		skipped = [];
	const seen = new Set();
	for (const ref of refs) {
		if (seen.has(ref.id)) continue;
		seen.add(ref.id);
		const file = library.get(ref.id);
		if (
			!file ||
			ref.parent ||
			file.parent ||
			ref.kind !== file.kind ||
			!Number.isSafeInteger(ref.revision) ||
			file.revision !== ref.revision
		)
			skipped.push(ref.name);
		else scope.push(file);
	}
	return { scope, skipped };
}

function fileMatches(file, hit, term, visit) {
	const entry = document.createElement('section');
	entry.innerHTML = `<h3><button type="button">${badge(file.kind)}<span>${escape(file.name)}</span></button></h3>
		<div class="preview-lines"></div>`;
	const link = entry.querySelector('button');
	link.title = 'Open file';
	link.onclick = () => visit(file);
	const lines = entry.querySelector('.preview-lines');
	for (const item of hit.passages?.items ?? [hit])
		lines.append(passageLine(item, term, (target) => visit(file, target)));
	if (hit.passages?.partial) {
		const note = document.createElement('p');
		note.textContent = 'Only some matching locations are shown.';
		entry.append(note);
	}
	return entry;
}

/** A local text lookup over this reply's attachments. It never adds to or sends the chat. */
export function searchAttachments({ refs, store, open, phrase = '' }) {
	if ($('dialog').open) return;
	const panel = document.createElement('div');
	panel.className = 'attachment-search';
	panel.innerHTML = `<p>Look for a phrase in the saved files attached to this reply. This search stays on your device.</p>
		<form role="search">
			<label class="sr-only" for="attachment-phrase">Find a phrase</label>
			<input id="attachment-phrase" type="search" maxlength="256" autocomplete="off" required autofocus placeholder="Enter text from the reply" />
			<button type="submit" class="primary">Find</button>
		</form>
		<div class="attachment-status" role="status"></div>
		<div class="attachment-results"></div>`;
	const input = panel.querySelector('input');
	const form = panel.querySelector('form');
	const status = panel.querySelector('[role="status"]');
	const results = panel.querySelector('.attachment-results');
	const search = createContentSearch(store);
	const dialog = choose('Find in attachments', panel);
	let generation = 0;
	const reset = () => {
		generation++;
		search.interrupt();
		results.replaceChildren();
		results.scrollTop = 0;
		status.textContent = '';
	};
	function visit(file, target) {
		dialog.close();
		task(() =>
			open(file.id, undefined, {
				focus: true,
				match: target && { target, revision: file.revision },
			}),
		);
	}

	async function lookup() {
		reset();
		const term = input.value.trim();
		if (!term) return input.focus();
		const request = generation;
		const current = () => request === generation && panel.isConnected && dialog.open;
		status.textContent = 'Checking attached files…';
		try {
			const files = await store.listInfo();
			if (!current()) return;
			const { scope, skipped } = attachedCopies(refs, files);
			const note = skipped.length
				? ' Skipped ' +
					skipped.slice(0, 5).join(', ') +
					(skipped.length > 5 ? ' and other files' : '') +
					' because the saved version is unavailable.'
				: '';
			if (!scope.length) {
				status.textContent = 'No matching file versions are available.' + note;
				return;
			}
			const added = new Set();
			search.run(scope, term, (update) => {
				if (!current()) return;
				for (const file of scope) {
					const hit = update.matches.get(file.id);
					if (!hit || added.has(file.id)) continue;
					added.add(file.id);
					results.append(fileMatches(file, hit, term, visit));
				}
				const summary =
					update.done && !added.size
						? (incompleteSearch(update, skipped.length) || 'No matching text found') + '. '
						: '';
				status.textContent = summary + searchProgress(update) + '.' + note;
			});
		} catch {
			if (current())
				status.textContent = 'Office could not read the attached files. Try searching again.';
		}
	}

	input.oninput = reset;
	// Escape in a search field usually clears its value first. Here it must cancel the
	// local scan and give focus back to the reply in one step, like closing Preview.
	input.onkeydown = (event) => {
		if (event.key !== 'Escape' || event.defaultPrevented || event.isComposing) return;
		event.preventDefault();
		event.stopPropagation();
		dialog.close();
	};
	form.onsubmit = (event) => {
		event.preventDefault();
		void lookup();
	};
	dialog.addEventListener(
		'close',
		() => {
			generation++;
			search.cancel();
			panel.remove();
		},
		{ once: true },
	);
	if (phrase) {
		input.value = phrase;
		input.select();
		void lookup();
	}
}
