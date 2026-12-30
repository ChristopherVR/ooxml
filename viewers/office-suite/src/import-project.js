import { fileSize } from './library-model.js';
import { offerComparison } from './compare-import.js';
import { planProjectFiles, projectLabel, restoreProject } from './project-restore.js';
import { $, badge, escape, notify, task } from './ui.js';

/** Preview is local and cancellable. Do not let the next dialog inherit bytes or callbacks. */
export function reviewProject(
	{ archive, examples },
	panel,
	trigger,
	{ store, library, visit, refresh, isEdited },
) {
	const dialog = $('dialog');
	const title = $('dialog-title');
	const heading = title.textContent;
	const previousClass = panel.className;
	panel.className = 'project-dialog';
	const previous = [...panel.childNodes];
	const operation = restoreProject(store, library);
	title.textContent = examples ? 'Sample project' : 'Import project ZIP';
	const message = examples
		? 'Checking file names…'
		: `Checking the files in <strong>${escape(archive.name)}</strong> on this device…`;
	panel.innerHTML = `<p role="status">${message}</p>
		<div class="project-actions"><button type="button">Cancel</button></div>`;
	const actions = panel.querySelector('.project-actions');
	const cancel = actions.querySelector('button');
	const feedback = document.createElement('p');
	feedback.setAttribute('role', 'alert');
	panel.append(feedback);
	const visible = () => dialog.open && actions.isConnected;
	let worker,
		comparison,
		timer,
		preparing = false,
		saving = false;
	function stop() {
		clearTimeout(timer);
		worker?.terminate();
		worker = undefined;
	}
	function closed() {
		if (visible()) return;
		stop();
		comparison?.reset();
		dialog.removeEventListener('close', closed);
		dialog.removeEventListener('cancel', back);
		// Closing a native dialog leaves its contents mounted until the next one opens.
		if (actions.isConnected) panel.replaceChildren();
	}
	function back(event) {
		event.preventDefault();
		if (saving || comparison?.back()) return;
		if (operation.imported) {
			dialog.close();
			return;
		}
		title.textContent = heading;
		panel.className = previousClass;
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
		panel.querySelector('[role="status"]').textContent = examples
			? 'No sample files were created.'
			: 'No files were imported.';
		feedback.textContent = message;
		cancel.textContent = 'Go back';
	}
	async function review(files) {
		stop();
		const entries = await store.listInfo();
		if (!visible()) return;
		const plan = planProjectFiles(files, entries);
		const proposed = projectLabel(archive?.name ?? 'Repair workshop', library().projects);
		panel.querySelector('[role="status"]').remove();
		const form = document.createElement('form');
		form.className = 'project-import';
		form.innerHTML = `<label>Project name<input type="text" name="project" maxlength="80" required /></label>
			<p>${examples ? 'Plan a community repair workshop. Choose the editable examples to create in My files.' : 'Choose which files to copy into My files. Existing files stay unchanged.'}</p>
			<div class="project-files" role="group" aria-label="${examples ? 'Sample files' : 'Files to import'}">${plan
				.map(
					({ name, kind, bytes, description }, index) =>
						`<label><input type="checkbox" checked />${badge(kind)}<span>${escape(name)}${description ? '<small>' + escape(description) + '</small>' : ''}${name !== files[index].name ? '<small>From ' + escape(files[index].name) + '</small>' : ''}</span>
				${bytes ? '<small>' + fileSize(bytes.length) + '</small>' : ''}</label>`,
				)
				.join('')}</div>
			<div class="project-count"><span role="status"></span><button class="text-link" type="button"></button></div>`;
		const field = form.querySelector('[name="project"]');
		field.value = proposed;
		const submit = document.createElement('button');
		submit.className = 'primary';
		submit.textContent = examples ? 'Create project' : 'Import project';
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
			status.textContent = picked.length + ' of ' + plan.length + ' selected';
			if (!examples)
				status.textContent +=
					' · ' + fileSize(picked.reduce((sum, entry) => sum + entry.bytes.length, 0));
			toggle.textContent = picked.length === plan.length ? 'Clear all' : 'Select all';
			comparison?.update();
			submit.disabled = !picked.length || saving;
		}
		toggle.onclick = () => {
			const checked = selected().length !== plan.length;
			for (const box of boxes) box.checked = checked;
			count();
		};
		form.onchange = count;
		if (!examples)
			comparison = offerComparison(
				form,
				files,
				boxes,
				count,
				{ store, library, isEdited },
				visible,
			);
		count();
		field.focus();
		field.select();
		form.onsubmit = async (event) => {
			event.preventDefault();
			const picked = selected();
			if (saving || preparing || !visible() || !picked.length) return;
			feedback.textContent = '';
			const controls = [field, ...boxes, toggle, submit];
			if (comparison) {
				comparison.reset();
				controls.push(comparison.picker);
			}
			for (const control of controls) control.disabled = true;
			try {
				if (examples && !operation.imported) {
					preparing = true;
					for (const entry of picked) {
						status.textContent = 'Preparing ' + entry.name + '…';
						entry.bytes ??= await entry.make();
						if (!visible()) return;
					}
				}
				preparing = false;
				saving = true;
				controls.push(cancel, $('dialog-close'));
				cancel.disabled = $('dialog-close').disabled = true;
				status.textContent =
					operation.imported || examples ? 'Creating project…' : 'Importing local copies…';
				const project = await operation.restore(field.value, picked, visible);
				if (!project) return;
				if (visible()) {
					dialog.close();
					visit(project);
					notify(
						(examples ? 'Created ' : 'Imported ') +
							project.files.length +
							(project.files.length === 1 ? ' file.' : ' files.'),
					);
				}
				void task(refresh);
			} catch (error) {
				if (visible())
					feedback.textContent = preparing
						? 'Office could not prepare these examples. Try again or choose fewer files.'
						: error.message;
				if (operation.imported) void task(refresh);
			} finally {
				if (saving) $('dialog-close').disabled = false;
				preparing = saving = false;
				if (visible()) {
					for (const control of controls) control.disabled = false;
					count();
					if (operation.imported) {
						for (const box of boxes) box.disabled = true;
						if (comparison) comparison.picker.disabled = true;
						toggle.hidden = true;
						submit.textContent = 'Finish project';
						cancel.textContent = 'Close';
					}
					field.focus();
				}
			}
		};
	}

	function show(files) {
		void review(files).catch(() =>
			failed('Office could not read the library. Go back and try again.'),
		);
	}
	if (examples) return show(examples.map((entry) => ({ ...entry })));
	const unreadable = 'Office could not check this ZIP. Go back and try again.';
	try {
		worker = new Worker(new URL('./project-archive-worker.js', import.meta.url), {
			type: 'module',
		});
		worker.onmessage = ({ data }) => {
			if (!worker) return;
			if (data?.files?.length) show(data.files);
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
		worker.postMessage(archive.slice());
	} catch {
		failed(unreadable);
	}
}
