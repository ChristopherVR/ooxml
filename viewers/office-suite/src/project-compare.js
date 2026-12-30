import { maxArchiveBytes, maxArchiveFiles, nameKey } from './archive-names.js';
import { sameSavedFile } from './content-search.js';
import { sha256Hex } from './samples.js';

export class ComparisonError extends Error {}
const stale = () =>
	new ComparisonError('The saved project changed. Compare it again before choosing files.');

// The saved bytes exclude open drafts. Carry the warning up to their containing documents.
function draftRoots(entries, isEdited) {
	const changed = new Set();
	for (const entry of entries.values()) {
		if (!isEdited(entry.id)) continue;
		let file = entry;
		while (file && !changed.has(file.id)) {
			changed.add(file.id);
			file = file.parent && entries.get(file.parent.id);
		}
	}
	return changed;
}

function snapshot(project, entries, isEdited) {
	const index = new Map(entries.map((file) => [file.id, file]));
	const drafts = draftRoots(index, isEdited);
	let remaining = maxArchiveBytes;
	// A project keeps the id of a file removed from the workspace, so that Undo can bring it back.
	const members = project.files.filter((id) => index.has(id));
	if (members.length > maxArchiveFiles)
		throw new ComparisonError('Choose a project with up to 100 saved files for comparison.');
	return members.map((id) => {
		const file = index.get(id);
		if (file.parent || !Number.isSafeInteger(file.size) || file.size < 0)
			throw new ComparisonError('A saved file is unavailable. Check the project and try again.');
		remaining -= file.size;
		if (remaining < 0)
			throw new ComparisonError('Choose a project totalling 128 MB or less for comparison.');
		return {
			id,
			kind: file.kind,
			name: file.name,
			revision: file.revision,
			size: file.size,
			edited: drafts.has(id),
		};
	});
}

/** Compare the archive's original names, before numbering imported copies. The digests live
 * only for this comparison. Read one saved document at a time and keep no saved file bytes. */
export async function compareProject(
	files,
	project,
	{ store, library, isEdited },
	active = () => true,
) {
	if (!active()) return;
	if (!globalThis.crypto?.subtle)
		throw new ComparisonError(
			'File comparison needs HTTPS or localhost. You can still choose files manually.',
		);
	const saved = snapshot(project, await store.listInfo(), isEdited);
	const stamp = JSON.stringify(saved);
	const label = project.name;
	async function current() {
		const entries = await store.listInfo();
		const latest = library().projects.find((p) => p.id === project.id);
		return (
			!!latest &&
			latest.name === label &&
			JSON.stringify(snapshot(latest, entries, isEdited)) === stamp
		);
	}
	const sizes = new Set(files.map((f) => f.bytes.byteLength));
	const hashes = new Map();
	for (const file of saved) {
		if (!active()) return;
		if (!sizes.has(file.size)) continue;
		const doc = await store.get(file.id);
		if (!active()) return;
		if (!sameSavedFile(file, doc) || doc.name !== file.name) throw stale();
		hashes.set(file.id, await sha256Hex(doc.bytes));
	}
	const items = [],
		matched = new Set();
	for (const file of files) {
		if (!active()) return;
		const key = nameKey(file.name);
		const names = saved.filter((s) => s.kind === file.kind && nameKey(s.name) === key);
		const hash = await sha256Hex(file.bytes);
		const identical = saved.filter(
			(s) => s.kind === file.kind && s.size === file.bytes.byteLength && hashes.get(s.id) === hash,
		);
		// Prioritise the file with the same name. A different draft may happen to have the same contents.
		const matches = names.length ? names : identical;
		for (const hit of matches) matched.add(hit.id);
		const hit = matches.length === 1 ? matches[0] : undefined;
		const state = !matches.length
			? 'new'
			: !hit
				? 'multiple'
				: identical.includes(hit)
					? 'same'
					: 'different';
		items.push({ state, saved: hit, canSkip: state === 'same' && !hit.edited });
	}
	if (!active()) return;
	if (!(await current())) throw stale();
	return { items, onlySaved: saved.filter((s) => !matched.has(s.id)), current };
}
