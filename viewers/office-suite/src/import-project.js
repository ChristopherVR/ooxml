import { fileSize } from './library-model.js';
import { planProjectFiles, projectLabel, restoreProject } from './project-restore.js';
import { $, badge, escape, notify, task } from './ui.js';

/** Preview is local and cancellable. Do not let the next dialog inherit bytes or callbacks. */
export function importProject(file, panel, trigger, { store, library, visit, refresh }) {
	const dialog = $('dialog');
	const title = $('dialog-title');
	const heading = title.textContent;
	const previous = [...panel.childNodes];
	const operation = restoreProject(store, library);
	title.textContent = 'Import project ZIP';
	panel.innerHTML = `<p role="status">Checking the files in <strong>${escape(file.name)}</strong> on this device…</p>
		<div class="project-actions"><button type="button">Cancel</button></div>`;
	const actions = panel.querySelector('.project-actions');
	const cancel = actions.querySelector('button');
	const feedback = document.createElement('p');
	feedback.setAttribute('role', 'alert');
	panel.append(feedback);
	const visible = () => dialog.open && actions.isConnected;
	let worker,
		timer,
		saving = false;
	function stop() {
		clearTimeout(timer);
		worker?.terminate();
		worker = undefined;
	}
	function closed() {
		if (visible()) return;
		stop();
		dialog.removeEventListener('close', closed);
		dialog.removeEventListener('cancel', back);
		// Closing a native dialog leaves its contents mounted until the next one opens.
		if (actions.isConnected) panel.replaceChildren();
	}
	function back(event) {
		event.preventDefault();
		if (saving) return;
		if (operation.imported) {
			dialog.close();
			return;
		}
		title.textContent = heading;
		panel.replaceChildren(...previous);
		closed();
		trigger.focus();
	}
	cancel.onclick = back;
	dialog.addEventListener('cancel', back);
	dialog.addEventListener('close', closed);
	cancel.focus();

	function failed(message) {
		stop();
		if (!visible()) return;
		panel.querySelector('[role="status"]').textContent = 'No files were imported.';
		feedback.textContent = message;
		cancel.textContent = 'Go back';
	}
	async function review(files) {
		stop();
		const entries = await store.listInfo();
		if (!visible()) return;
		const plan = planProjectFiles(files, entries);
		const proposed = projectLabel(file.name, library().projects);
		panel.querySelector('[role="status"]').remove();
		const form = document.createElement('form');
		form.className = 'project-import';
		form.innerHTML = `<label>Project name<input type="text" name="project" maxlength="80" required /></label>
			<p>Choose which files to copy into My files. Existing files stay unchanged.</p>
			<div class="project-files" role="group" aria-label="Files to import">${plan
				.map(
					({ name, kind, bytes }, index) =>
						`<label><input type="checkbox" checked />${badge(kind)}<span>${escape(name)}${name !== files[index].name ? '<small>From ' + escape(files[index].name) + '</small>' : ''}</span>
				<small>${fileSize(bytes.length)}</small></label>`,
				)
				.join('')}</div>
			<div class="project-count"><span role="status"></span><button class="text-link" type="button"></button></div>`;
		const field = form.querySelector('[name="project"]');
		field.value = proposed;
		const submit = document.createElement('button');
		submit.className = 'primary';
		submit.textContent = 'Import project';
		actions.append(submit);
		form.append(actions);
		panel.prepend(form);
		const boxes = [...form.querySelectorAll('[type=checkbox]')];
		const selected = () => plan.filter((_, index) => boxes[index].checked);
		const status = form.querySelector('[role=status]');
		const toggle = form.querySelector('.project-count button');
		toggle.hidden = boxes.length < 2;
		function count() {
			const picked = selected();
			const total = picked.reduce((sum, entry) => sum + entry.bytes.length, 0);
			status.textContent = picked.length + ' of ' + plan.length + ' selected · ' + fileSize(total);
			toggle.textContent = picked.length === plan.length ? 'Clear all' : 'Select all';
			submit.disabled = !picked.length || saving;
		}
		toggle.onclick = () => {
			const checked = selected().length !== plan.length;
			for (const box of boxes) box.checked = checked;
			count();
		};
		form.onchange = count;
		count();
		field.focus();
		field.select();
		form.onsubmit = async (event) => {
			event.preventDefault();
			if (saving || !visible() || !selected().length) return;
			saving = true;
			feedback.textContent = '';
			status.textContent = operation.imported ? 'Creating project…' : 'Importing local copies…';
			const controls = [field, ...boxes, toggle, submit, cancel, $('dialog-close')];
			for (const control of controls) control.disabled = true;
			try {
				const project = await operation.restore(field.value, selected(), visible);
				if (!project) return;
				if (visible()) {
					dialog.close();
					visit(project);
					notify(
						'Imported ' +
							project.files.length +
							(project.files.length === 1 ? ' file.' : ' files.'),
					);
				}
				void task(refresh);
			} catch (error) {
				if (visible()) feedback.textContent = error.message;
				if (operation.imported) void task(refresh);
			} finally {
				$('dialog-close').disabled = false;
				saving = false;
				if (visible()) {
					for (const control of controls) control.disabled = false;
					count();
					if (operation.imported) {
						for (const box of boxes) box.disabled = true;
						toggle.hidden = true;
						submit.textContent = 'Finish project';
						cancel.textContent = 'Close';
					}
					field.focus();
				}
			}
		};
	}

	const unreadable = 'Office could not check this ZIP. Go back and try again.';
	try {
		worker = new Worker(new URL('./project-archive-worker.js', import.meta.url), {
			type: 'module',
		});
		worker.onmessage = ({ data }) => {
			if (!worker) return;
			if (data?.files?.length)
				void review(data.files).catch(() =>
					failed('Office could not read the library. Go back and try again.'),
				);
			else failed(data?.error || unreadable);
		};
		worker.onerror = worker.onmessageerror = (event) => {
			event.preventDefault();
			if (worker) failed(unreadable);
		};
		timer = setTimeout(
			() => failed('The ZIP took too long to check. Try a smaller group of files.'),
			60000,
		);
		worker.postMessage(file.slice());
	} catch {
		failed(unreadable);
	}
}
