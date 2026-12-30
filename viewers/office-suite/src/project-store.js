/** Projects are lists of file IDs in a local profile. Documents keep their own storage and history. */
export const projectKey = (profileId) => 'ooxml-suite-projects-' + profileId;
const validId = (id) => typeof id === 'string' && /^[\w-]{1,100}$/u.test(id);

export function readProjects(storage, profileId) {
	const key = projectKey(profileId);
	let original, projects;
	try {
		storage ??= globalThis.localStorage;
		original = storage.getItem(key);
		projects = original === null ? [] : JSON.parse(original);
		if (
			!Array.isArray(projects) ||
			!projects.every(
				(p) =>
					p &&
					validId(p.id) &&
					typeof p.name === 'string' &&
					p.name.trim() &&
					p.name.length <= 80 &&
					Array.isArray(p.files) &&
					p.files.every(validId),
			) ||
			new Set(projects.map((p) => p.id)).size !== projects.length
		)
			throw new Error();
	} catch (cause) {
		throw new Error('Could not read these projects. Check browser storage and reopen Projects.', {
			cause,
		});
	}
	// Do not replace a newer list from another tab, or discard a damaged list after a failed read.
	function commit(next) {
		try {
			if (storage.getItem(key) !== original) return false;
			const saved = JSON.stringify(next);
			storage.setItem(key, saved);
			original = saved;
			projects = next;
		} catch (cause) {
			throw new Error(
				'The project could not be saved on this device. Check browser storage and try again.',
				{ cause },
			);
		}
		return true;
	}
	function replace(next) {
		if (!commit(next))
			throw new Error('Projects changed in another window. Reopen Projects and try again.');
	}
	return {
		get projects() {
			return projects;
		},
		save({ id, name, files }) {
			const label = name.trim();
			if (!label || label.length > 80)
				throw new Error('Enter a project name of up to 80 characters.');
			if (projects.some((p) => p.id !== id && p.name.toLowerCase() === label.toLowerCase()))
				throw new Error('This project name is already in use. Choose another name.');
			if (id && !projects.some((p) => p.id === id))
				throw new Error('This project no longer exists.');
			const next = { id: id ?? crypto.randomUUID(), name: label, files: [...new Set(files)] };
			if (!next.files.every(validId)) throw new Error('Select files from this workspace.');
			replace([next, ...projects.filter((p) => p.id !== id)]);
			return next;
		},
		remove(id) {
			replace(projects.filter((p) => p.id !== id));
		},
	};
}
