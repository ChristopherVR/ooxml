/**
 * What the workspace asks about documents and their files on disk (see disk-commands.js). That code
 * loads with the first document, so Home does not wait for it; until then no document has a file.
 */
export function mountDiskLinks(deps) {
	let links, loading;
	const load = () =>
		(loading ??= import('./disk-commands.js').then(
			({ mountDiskCommands }) => {
				links = mountDiskCommands(deps);
				deps.render();
				return links;
			},
			(cause) => {
				loading = undefined;
				throw new Error('Office could not load saving to disk. Reload the app to try again.', {
					cause,
				});
			},
		));
	return {
		track: async (doc) => (await load()).track(doc),
		/** See disk-commands.js: an error that carries `doc` left that document in the library. */
		async open(item, target, source) {
			const { id, name, bytes } = item;
			const loaded = await load().catch(async (cause) => {
				const doc = id ? await deps.store.get(id) : await deps.store.create(name, bytes);
				throw Object.assign(cause, { doc });
			});
			return loaded.open(item, target, source);
		},
		stop: async (id) => (await load()).stop(id),
		/** Forgets the files of removed documents; the returned function brings them back. */
		forget: async (ids) => (await load()).forget(ids),
		save: (id, saveLocal) => (links ? links.save(id, saveLocal) : saveLocal()),
		behind: async (docs) => links?.behind(docs),
		name: (id) => links?.name(id),
		status: (doc) => links?.status(doc),
		label: (doc) => links?.label(doc),
		update: (session) => links?.update(session),
	};
}
