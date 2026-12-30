import { $, badge, choose, escape, task } from './ui.js';
import { icon } from './icons.js';

export function showProjects({ library, files, selected = [], edit, visit, transfer, sample }) {
	if ($('dialog').open) return;
	const docs = files.filter((file) => !file.parent);
	const present = new Set(docs.map((file) => file.id));
	const panel = document.createElement('div');
	panel.className = 'project-dialog';
	function show(title, markup) {
		panel.innerHTML = markup + '<p role="alert"></p>';
		if ($('dialog').open) $('dialog-title').textContent = title;
		else choose(title, panel);
	}
	function submit(action) {
		try {
			const project = action();
			$('dialog').close();
			visit(project);
		} catch (error) {
			panel.querySelector('[role="alert"]').textContent = error.message;
		}
	}
	function offerImport() {
		if (selected.length) return;
		const actions = panel.querySelector('.project-actions');
		const button = document.createElement('button');
		button.type = 'button';
		button.textContent = 'Import project ZIP…';
		const picker = document.createElement('input');
		picker.type = 'file';
		picker.accept = '.zip';
		picker.hidden = true;
		button.onclick = () => picker.click();
		picker.onchange = async () => {
			const file = picker.files[0];
			picker.value = '';
			if (!file) return;
			try {
				const { reviewProject } = await import('./import-project.js');
				if (button.isConnected && $('dialog').open)
					reviewProject({ archive: file }, panel, button, transfer);
			} catch {
				if (button.isConnected)
					panel.querySelector('[role="alert"]').textContent =
						'Office could not open the ZIP importer. Try again.';
			}
		};
		actions.prepend(picker, button);
		const example = document.createElement('button');
		example.type = 'button';
		example.className = 'text-link';
		example.textContent = 'Try a sample project';
		example.onclick = () => task(() => sample(panel, example));
		actions.prepend(example);
	}
	function remove(project) {
		const draft = [...panel.childNodes];
		const title = $('dialog-title').textContent;
		show(
			'Delete project',
			`<p>Remove the group “${escape(project.name)}”? All files will stay in My files.</p>
			<div class="project-actions"><button data-cancel>Cancel</button><button data-confirm>Delete project</button></div>`,
		);
		const dialog = $('dialog');
		const cancel = panel.querySelector('[data-cancel]');
		const clear = () => dialog.removeEventListener('cancel', restore);
		function restore(event) {
			event.preventDefault();
			clear();
			dialog.removeEventListener('close', clear);
			$('dialog-title').textContent = title;
			panel.replaceChildren(...draft);
			panel.querySelector('[data-delete]').focus();
		}
		cancel.onclick = restore;
		dialog.addEventListener('cancel', restore);
		dialog.addEventListener('close', clear, { once: true });
		cancel.focus();
		panel.querySelector('[data-confirm]').onclick = () => submit(() => library.remove(project.id));
	}
	function manage(project) {
		// Another window can create a file between the metadata read and this dialog.
		// A rename must retain any membership the current list cannot show.
		const members = new Set(project?.files ?? selected.filter((id) => present.has(id)));
		show(
			project ? 'Manage project' : 'New project',
			`<form>
			<label>Project name<input type="text" maxlength="80" name="project" required value="${escape(project?.name ?? '')}" /></label>
			<p>Choose files from this workspace. A file can be part of several projects.</p>
			${
				docs.length
					? `<label class="sr-only" for="project-filter">Filter project files</label><input type="search" placeholder="Find a file" id="project-filter" />
			<div class="project-files" role="group" aria-label="Project files">${docs
				.map(
					(file) =>
						`<label><input type="checkbox" value="${escape(file.id)}" ${members.has(file.id) ? 'checked' : ''} />${badge(file.kind)}<span>${escape(file.name)}</span></label>`,
				)
				.join('')}</div><p class="project-count" role="status"></p>`
					: '<p>After you open a file, choose Manage project to add it here.</p>'
			}
			<div class="project-actions">${project ? '<button type="button" data-delete>Delete project</button>' : ''}
			<button class="primary">${project ? 'Save changes' : 'Create project'}</button></div></form>`,
		);
		const form = panel.querySelector('form');
		if (!project) offerImport();
		const name = form.querySelector('[name="project"]');
		name.focus();
		name.select();
		if (project) form.querySelector('[data-delete]').onclick = () => remove(project);
		if (docs.length) {
			const filter = $('project-filter');
			const labels = [...form.querySelectorAll('.project-files label')];
			const count = () => {
				const matches = labels.filter((label) => !label.hidden).length;
				const checked = [...members].filter((id) => present.has(id)).length;
				form.querySelector('.project-count').textContent =
					(matches ? '' : 'No matches. ') + checked + ' selected';
			};
			filter.oninput = () => {
				const term = filter.value.trim().toLowerCase();
				labels.forEach((label, i) => {
					label.hidden = !docs[i].name.toLowerCase().includes(term);
				});
				count();
			};
			form.onchange = (event) => {
				const box = event.target;
				if (box.type !== 'checkbox') return;
				if (box.checked) members.add(box.value);
				else members.delete(box.value);
				count();
			};
			count();
		}
		form.onsubmit = (event) => {
			event.preventDefault();
			submit(() => library.save({ id: project?.id, name: name.value, files: [...members] }));
		};
	}
	if (edit) {
		const target = library.projects.find((project) => project.id === edit);
		if (target) return manage(target);
		visit(null);
		throw new Error('This project was removed in another window. Your files are still available.');
	}
	if (!library.projects.length) return manage();
	const adding = selected.length > 0;
	show(
		adding ? 'Add to project' : 'Projects',
		`<p>${adding ? 'Choose a project for the selected files.' : 'Group related files to find and search them together. Your files stay in My files.'}</p>
		<div class="project-list">${library.projects
			.map((p, i) => {
				const count = p.files.filter((id) => present.has(id)).length;
				return `<button data-project="${i}">${icon('folder')}<strong>${escape(p.name)}</strong><small>${count} ${count === 1 ? 'file' : 'files'}</small>${icon('forward')}</button>`;
			})
			.join('')}</div>
		<div class="project-actions"><button class="primary" data-new>${icon('add')}New project</button></div>`,
	);
	offerImport();
	panel.querySelector('[data-new]').onclick = () => manage();
	for (const button of panel.querySelectorAll('[data-project]'))
		button.onclick = () => {
			const project = library.projects[Number(button.dataset.project)];
			submit(() =>
				adding ? library.save({ ...project, files: [...project.files, ...selected] }) : project,
			);
		};
}
