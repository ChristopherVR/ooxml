/** The rail chooses a collection. The toolbar narrows it without changing collection. */
export function libraryScope(files, { kind, favourites, project }) {
	const members = project ? new Set(project.files) : null;
	return files
		.filter(
			(file) =>
				!file.parent &&
				(!kind || file.kind === kind) &&
				(!favourites || favourites.has(file.id)) &&
				(!members || members.has(file.id)),
		)
		.sort((a, b) => b.modified - a.modified);
}

const names = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });

/** Keep most recently modified first for equal names or sizes. */
export function libraryResults(scope, term, matches, sort) {
	const query = term.toLowerCase();
	const rows = scope.filter(
		(file) => file.name.toLowerCase().includes(query) || matches.has(file.id),
	);
	switch (sort) {
		case 'name':
			return rows.sort((a, b) => names.compare(a.name, b.name));
		case 'reverse':
			return rows.sort((a, b) => names.compare(b.name, a.name));
		case 'size':
			return rows.sort((a, b) => b.size - a.size);
		case 'oldest':
			return rows.sort((a, b) => a.modified - b.modified);
		default:
			return rows;
	}
}

export function fileSize(bytes) {
	if (bytes < 1024) return `${bytes} B`;
	if (bytes < 1024 * 1024) return `${Math.ceil(bytes / 1024)} KB`;
	return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

/** Friendly names are unique within the live library, even after gaps and manual renames. */
export function unusedName(files, base, extension, numbered = false) {
	const taken = new Set(files.map((file) => file.name.toLowerCase()));
	let suffix = numbered ? 1 : 0;
	for (;;) {
		const name = `${base}${suffix ? ' ' + suffix : ''}.${extension}`;
		if (!taken.has(name.toLowerCase())) return name;
		suffix = suffix ? suffix + 1 : 2;
	}
}

/** A result points at saved bytes. Never move the selection in a different or edited version. */
export function revealMatch(sessions, id, { target, revision, stale }) {
	const session = sessions.sessions.get(id);
	if (!session || session.loading || session.preview || session.object) return;
	const changed = session.doc.revision !== revision || sessions.isEdited(id);
	if (changed) {
		// A cited place is still worth a look in a later version, as long as the user is told.
		if (!stale) return;
		stale();
	}
	try {
		const { editor } = session;
		if (target.type === 'slide' && !target.elementId) editor.view.go(target.slideIndex);
		else if (
			(target.type !== 'cells' && target.type !== 'sheet') ||
			!editor.view?.state().format?.editing
		)
			editor.reveal(target);
	} catch {
		// The editor could not resolve a target in a repaired file. Leave the document open.
	}
}

export function searchProgress({ checked, skipped, partial, total, done }) {
	if (!done) return `Searching saved copies… ${checked + skipped} of ${total}`;
	return [
		`${checked} saved ${checked === 1 ? 'file' : 'files'} checked`,
		partial && `${partial} partially read`,
		skipped && `${skipped} skipped`,
	]
		.filter(Boolean)
		.join(' · ');
}

/** Only a complete scan can rule out a phrase in all the requested files. */
export function incompleteSearch({ done, checked, skipped, partial }, unavailable = 0) {
	if (!done || !(skipped || partial || unavailable)) return '';
	return checked ? 'No matches in the text checked' : 'Saved text could not be checked';
}
