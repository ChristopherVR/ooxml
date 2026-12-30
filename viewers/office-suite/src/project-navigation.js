/** Local project links carry an id only. The active profile supplies all names and members. */
import { currentProfile } from './profile-state.js';
import { projectKey, readProjects } from './project-store.js';
import { product } from './product.js';
import { $, notify, task } from './ui.js';
import { reportSuiteError } from './errors.js';

const library = () => readProjects(undefined, currentProfile().id);

export function projectRoute() {
	return !product && /^#\/project\/([\w-]{1,100})$/u.exec(location.hash)?.[1];
}

export function mountProjects({ store, current, visit, sync, refresh, isEdited }) {
	const transfer = { store, library, visit, refresh, isEdited };
	async function sample(panel, trigger) {
		const [{ reviewProject }, { workshopFiles }] = await Promise.all([
			import('./import-project.js'),
			import('./workshop-project.js'),
		]);
		if (trigger.isConnected && $('dialog').open)
			reviewProject({ examples: workshopFiles }, panel, trigger, transfer);
	}
	function find(id) {
		try {
			return library().projects.find((entry) => entry.id === id);
		} catch (error) {
			reportSuiteError(error);
		}
	}
	function restore(id) {
		const project = find(id);
		visit(project);
		if (!project) notify('This project is unavailable in this workspace. Showing My files.');
	}
	async function browse(selected = [], edit) {
		const [{ showProjects }, files] = await Promise.all([
			import('./projects.js'),
			store.listInfo(),
		]);
		showProjects({
			library: library(),
			transfer,
			sample,
			files,
			selected,
			edit,
			visit: (project) => visit(project, files),
		});
	}

	// Creation and conversion can outlive a change to the project in either window. Always
	// append to the latest membership. The document has already been saved to My files.
	function add(projectId, fileId) {
		if (!projectId) return;
		try {
			const latest = library();
			const project = latest.projects.find((p) => p.id === projectId);
			if (!project) throw new Error('Missing project.');
			const next = latest.save({ ...project, files: [...project.files, fileId] });
			if (current()?.id === projectId) sync(next);
		} catch {
			reportSuiteError(
				undefined,
				'The file was saved in My files, but could not be added to the project. Check Projects and try adding it again.',
			);
		}
	}

	window.addEventListener('storage', (event) => {
		const project = current();
		if (!project || (event.key !== null && event.key !== projectKey(currentProfile().id))) return;
		const updated = find(project.id);
		sync(updated);
		if (!updated)
			notify('This project was removed in another window. Your files are still available.');
		task(refresh);
	});
	/** The projects a question can be about: `{ id, name, files }`, none in a standalone app. */
	function list() {
		if (product) return [];
		try {
			return library().projects;
		} catch {
			// Opening Projects explains a damaged list. A chat works without it.
			return [];
		}
	}
	return { browse, restore, add, sample, list };
}
