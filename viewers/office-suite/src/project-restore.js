import { entryName, nameKey } from './archive-names.js';

/** Leave filenames that can be kept available to their owners before numbering copies. */
export function planProjectFiles(files, existing) {
	const taken = new Set(existing.filter((file) => !file.parent).map((file) => nameKey(file.name)));
	const reserved = new Set([...taken, ...files.map((file) => nameKey(file.name))]);
	return files.map((file) =>
		taken.has(nameKey(file.name)) ? { ...file, name: entryName(file.name, reserved) } : file,
	);
}

export function projectLabel(filename, projects) {
	const base = filename.replace(/\.zip$/iu, '').trim() || 'Imported project';
	const taken = new Set(projects.map((p) => p.name.toLowerCase()));
	for (let i = 1; ; i++) {
		const suffix = i === 1 ? '' : ' (' + i + ')';
		const name =
			base
				.slice(0, 80 - suffix.length)
				.replace(/[\uD800-\uDBFF]$/u, '')
				.trimEnd() + suffix;
		if (!taken.has(name.toLowerCase())) return name;
	}
}

/**
 * Files and membership use different stores. Commit all new files together, then link them.
 * Keep the committed IDs across a failed membership write, so a retry can never add copies.
 */
export function restoreProject(store, library) {
	let ids;
	return {
		get imported() {
			return Boolean(ids);
		},
		async restore(label, files, current = () => true) {
			const name = label.trim();
			if (!name || name.length > 80)
				throw new Error('Enter a project name of up to 80 characters.');
			if (library().projects.some((p) => p.name.toLowerCase() === name.toLowerCase()))
				throw new Error('This project name is already in use. Choose another name.');
			if (!files.length) throw new Error('Choose at least one file for the project.');
			let entries;
			try {
				entries = await store.listInfo();
			} catch {
				throw new Error('Office could not check the file list. Try again.');
			}
			if (!current()) return;
			if (!ids) {
				if (planProjectFiles(files, entries).some((file, i) => file.name !== files[i].name))
					throw new Error(
						'The file list changed in another window. Go back and choose the ZIP again to review the names.',
					);
				const changes = files.map(({ name, kind, bytes }) => ({
					document: {
						id: crypto.randomUUID(),
						name,
						kind,
						bytes,
						modified: Date.now(),
						revision: 1,
					},
					expected: 0,
				}));
				try {
					await store.commit(changes);
				} catch {
					throw new Error(
						'No files were added. Check available storage on this device and try again.',
					);
				}
				ids = changes.map(({ document }) => document.id);
			} else {
				const present = new Set(entries.map(({ id }) => id));
				if (ids.some((id) => !present.has(id)))
					throw new Error(
						'An imported copy was removed. Close this dialog and group the remaining files from My files.',
					);
			}
			try {
				return library().save({ name, files: ids });
			} catch {
				throw new Error(
					'Your copies are in My files. Check the project name and storage, then retry to group those same files.',
				);
			}
		},
	};
}
