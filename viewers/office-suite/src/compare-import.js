import { wordDiff } from './ai/text-diff.js';
import { compareProject, ComparisonError } from './project-compare.js';
import { previewReader } from './saved-preview.js';
import { escape } from './ui.js';

function describe({ state, saved }, name) {
	if (state === 'new') return 'New to this project';
	if (state === 'multiple') return 'Several possible matches';
	const result =
		state === 'different'
			? 'Different'
			: saved.name === name
				? 'Identical'
				: 'Identical to ' + saved.name;
	return saved.edited ? result + ' · Unsaved edits here' : result;
}

function summary(items) {
	return [
		['same', 'identical'],
		['different', 'different'],
		['new', 'new'],
		['multiple', 'uncertain'],
	]
		.map(([state, label]) => {
			const n = items.filter((item) => item.state === state).length;
			return n ? n + ' ' + label : '';
		})
		.filter(Boolean)
		.join(' · ');
}

function changes(container, result) {
	container.replaceChildren();
	if (!result) {
		container.textContent = 'Could not compare these files. Check both copies in the editor.';
		return;
	}
	const { items, partial } = result;
	if (partial)
		container.textContent =
			'Only part of the content was compared. Some differences may be missing.';
	else if (!items.length)
		container.textContent = 'The content checked matches. Other parts of the files differ.';
	for (const { location, before, after } of items) {
		const section = document.createElement('section');
		section.innerHTML =
			'<strong></strong><div><small>Saved</small></div><div><small>In ZIP</small></div>';
		section.firstElementChild.textContent = location;
		const [left, right] = section.querySelectorAll('div');
		if (before === undefined) left.append('No entry here');
		if (after === undefined) right.append('No entry here');
		// Keep the same word boundaries as the editor's change review. Only the changed
		// words are marked, so a new value is easy to spot beside an unchanged formula.
		const diff = wordDiff(before ?? '', after ?? '');
		for (const part of [...diff.childNodes]) {
			if (part.nodeName !== 'INS') left.append(part.cloneNode(true));
			if (part.nodeName !== 'DEL') right.append(part);
		}
		container.append(section);
	}
}

/** The project picker is optional. Comparison never writes a file or silently changes a selection. */
export function offerComparison(form, files, boxes, count, workspace, visible) {
	const projects = workspace.library().projects;
	if (!projects.length) return;
	const fields = document.createElement('div');
	fields.className = 'project-fields';
	fields.innerHTML =
		'<label>Compare with saved project<select><option value="">No comparison</option></select></label>';
	const picker = fields.querySelector('select');
	for (const project of projects) picker.add(new Option(project.name, project.id));
	form.prepend(fields);
	fields.prepend(form.querySelector(':scope > label'));
	const list = form.querySelector('.project-files');
	const note = document.createElement('div');
	note.className = 'project-differences';
	note.innerHTML =
		'<span role="status"></span><button class="text-link" type="button" hidden>Deselect identical</button>';
	const message = note.querySelector('span');
	const skip = note.querySelector('button');
	list.before(note);
	const rows = boxes.map((box) => {
		const label = box.closest('label');
		const row = document.createElement('div');
		row.className = 'project-file-row';
		label.before(row);
		row.append(label);
		return row;
	});
	const panel = document.createElement('div');
	panel.className = 'project-text-changes';
	panel.hidden = true;
	form.after(panel);
	const reader = previewReader();
	let updateSelection,
		request = 0,
		trigger;
	function back() {
		if (!trigger) return false;
		reader.cancel();
		panel.hidden = true;
		panel.replaceChildren();
		form.hidden = false;
		trigger.focus();
		trigger = undefined;
		return true;
	}
	function show(button, saved, file) {
		trigger = button;
		form.hidden = true;
		panel.hidden = false;
		const scope =
			file.kind === 'pptx'
				? 'Slide text, speaker notes and chart data by position. Check pictures, layout and source workbooks separately.'
				: 'Visible text by location, compared with the saved copy. Moving content can change several locations. Check formatting and pictures separately.';
		panel.innerHTML =
			'<button type="button" class="text-link">Back to files</button><h3>' +
			escape(file.name) +
			'</h3>' +
			'<p>' +
			scope +
			'</p>' +
			'<div role="status">Comparing files…</div>';
		const close = panel.querySelector('button');
		close.onclick = back;
		close.focus();
		reader.compare(workspace.store, saved, file, (result) => {
			if (visible() && trigger === button) changes(panel.querySelector('[role=status]'), result);
		});
	}
	function reset() {
		request++;
		reader.cancel();
		picker.value = '';
		skip.hidden = true;
		skip.onclick = null;
		updateSelection = undefined;
		note.querySelector('details')?.remove();
		message.textContent = '';
		for (const row of rows) {
			row.querySelector('.file-comparison')?.remove();
			row.querySelector('button')?.remove();
		}
	}
	picker.onchange = async () => {
		const selected = picker.value;
		reset();
		if (!selected) return;
		picker.value = selected;
		const version = request;
		const active = () => visible() && version === request;
		const fail = (error) => {
			if (!active()) return;
			reset();
			message.textContent =
				error instanceof ComparisonError
					? error.message
					: 'The comparison could not finish. Choose the project again or select files manually.';
		};
		message.textContent = 'Checking saved files on this device…';
		try {
			const project = workspace.library().projects.find((p) => p.id === selected);
			if (!project)
				throw new ComparisonError(
					'That project is no longer available. Choose a different project.',
				);
			picker.selectedOptions[0].textContent = project.name;
			const comparison = await compareProject(files, project, workspace, active);
			if (!active()) return;
			const { items, onlySaved } = comparison;
			message.textContent = summary(items);
			if (onlySaved.length) {
				const details = document.createElement('details');
				details.innerHTML =
					'<summary>Only in the saved project (' +
					onlySaved.length +
					')</summary>' +
					onlySaved.map((f) => '<div>' + escape(f.name) + '</div>').join('');
				note.append(details);
			}
			for (const [i, item] of items.entries()) {
				const tag = document.createElement('small');
				tag.className = 'file-comparison';
				if (item.canSkip) tag.dataset.identical = '';
				tag.textContent = describe(item, files[i].name);
				rows[i].querySelector('label > span:last-of-type').append(tag);
				if (item.state !== 'different') continue;
				const button = document.createElement('button');
				button.type = 'button';
				button.className = 'text-link';
				button.textContent = files[i].kind === 'pptx' ? 'Compare text and data' : 'Compare text';
				button.setAttribute('aria-label', button.textContent + ' in ' + files[i].name);
				button.onclick = () => show(button, item.saved, files[i]);
				rows[i].append(button);
			}
			const identical = boxes.filter((_, i) => items[i].canSkip);
			skip.hidden = !identical.length;
			const hasIdentical = () => identical.some((box) => box.checked);
			updateSelection = () => {
				skip.textContent = hasIdentical() ? 'Deselect identical' : 'Select identical';
			};
			updateSelection();
			skip.onclick = async () => {
				try {
					const current = await comparison.current();
					if (!active()) return;
					if (!current)
						throw new ComparisonError(
							'The project changed. Compare it again to update these results.',
						);
					const checked = !hasIdentical();
					for (const box of identical) box.checked = checked;
					count();
				} catch (error) {
					fail(error);
				}
			};
		} catch (error) {
			fail(error);
		}
	};
	return { picker, reset, back, update: () => updateSelection?.() };
}
