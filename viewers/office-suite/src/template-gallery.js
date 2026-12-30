import { $, apps, badge, choose, escape, task } from './ui.js';
import { icon } from './icons.js';
import { starters } from './starters.js';

export const blankNames = {
	docx: 'Document',
	xlsx: 'Workbook',
	pptx: 'Presentation',
	vsdx: 'Drawing',
};

function blank(app) {
	return `<button type="button" data-create="${app.id}" data-start="${app.id}" title="Create a blank ${blankNames[app.id].toLowerCase()}">
		<span class="start-icon" aria-hidden="true">${badge(app.id)}</span>
		<span><strong>${blankNames[app.id]}</strong><small>${app.name}</small></span>${icon('add')}
	</button>`;
}

function tile({ id, kind, title, description }) {
	const app = apps.find((a) => a.id === kind);
	return `<button type="button" data-template-id="${id}" data-kind="${kind}" title="${escape(description)}">
		<span class="template-art" aria-hidden="true">
			<svg viewBox="0 0 248 134"><use href="#preview-${id}"/></svg>
		</span>
		<span class="template-caption">${badge(kind)}<strong>${escape(title)}</strong><small>${app.name}</small></span>
		<span class="template-description">${escape(description)}</span>
	</button>`;
}

export function mountTemplates({ create, currentKind, importToProject, sample }) {
	$('quick-create').innerHTML = apps.map(blank).join('');
	const gallery = $('featured-templates');
	let scope;
	function featured(show, kind) {
		$('template-section').hidden = !show;
		if (!show || scope === (kind || 'all')) return;
		scope = kind || 'all';
		$('template-section').querySelector('[data-templates]').textContent = kind
			? apps.find((app) => app.id === kind).name + ' templates'
			: 'All templates';
		const items = kind
			? starters.filter((item) => item.kind === kind)
			: apps.map((app) => starters.find((item) => item.kind === app.id));
		gallery.innerHTML = items.map(tile).join('');
	}
	function browse(project) {
		const kind = currentKind();
		const content = document.createElement('div');
		content.className = 'template-gallery';
		content.innerHTML = `<div class="create-row">${apps
			.filter((a) => !kind || a.id === kind)
			.map(blank)
			.join('')}</div>
			<div class="template-heading"><h3>Templates</h3></div><div class="template-grid">${starters
				.filter((item) => !kind || item.kind === kind)
				.map(tile)
				.join('')}</div>`;
		if (project) {
			content.dataset.projectId = project.id;
			const destination = document.createElement('div');
			destination.className = 'project-destination';
			destination.innerHTML = `<span>Add to <strong>${escape(project.name)}</strong></span>
				<button class="text-link" type="button">${icon('open')}Import a file</button>`;
			destination.querySelector('button').onclick = () => {
				$('dialog').close();
				importToProject(project.id);
			};
			content.prepend(destination);
		}
		if (sample && !kind && !project) {
			const example = document.createElement('button');
			example.type = 'button';
			example.className = 'text-link sample-project';
			example.title = 'Explore a repair workshop in five editable Office files';
			example.innerHTML = `${icon('folder')}Try a sample project`;
			example.onclick = () => task(() => sample(content, example));
			content.querySelector('.template-heading').append(example);
		}
		const dialog = choose(project ? 'Create in project' : 'Create a file', content);
		// Do not leave a second set of hidden create buttons in the workspace after closing.
		dialog.addEventListener('close', () => content.remove(), { once: true });
	}
	document.addEventListener('click', (event) => {
		const button = event.target.closest('button');
		if (!button) return;
		if (button.hasAttribute('data-templates')) return browse();
		const item =
			button.dataset.templateId && starters.find((entry) => entry.id === button.dataset.templateId);
		if (!item && (!button.dataset.create || !button.closest('#quick-create, .template-gallery')))
			return;
		const dialog = button.closest('.template-gallery');
		if (dialog) $('dialog').close();
		// Keep the originating tile available for retry, without moving focus back
		// if the user switches tasks while the new file is being prepared.
		else button.focus({ preventScroll: true });
		task(() =>
			create(item?.kind ?? button.dataset.create, undefined, item, dialog?.dataset.projectId),
		);
	});
	return { featured, browse };
}
