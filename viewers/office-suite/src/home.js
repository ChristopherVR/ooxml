import { $, apps } from './ui.js';
import { currentProfile } from './profile-state.js';
import { fileSize, incompleteSearch, libraryScope, searchProgress } from './library-model.js';
import { mountFileRows } from './library-rows.js';
import { product } from './product.js';

const key = () => `suite-favourites-${currentProfile().id}`;
function readFavourites() {
	const raw = localStorage.getItem(key());
	if (raw === null) return new Set();
	const items = JSON.parse(raw);
	if (!Array.isArray(items)) throw new Error('Invalid favourites list.');
	return new Set(items);
}
function displayedFavourites() {
	try {
		return readFavourites();
	} catch {
		// Home can still show documents when the preference store is unavailable.
		return new Set();
	}
}
export function setFavourites(ids, selected) {
	// Never use the display fallback for a write: it could erase the existing list.
	const items = readFavourites();
	for (const id of ids) {
		if (selected) items.add(id);
		else items.delete(id);
	}
	localStorage.setItem(key(), JSON.stringify([...items]));
}

/** The rail chooses Home, a collection or an app. Filtering files never changes the rail. */
export function mountLibrary({
	store,
	open,
	ask,
	archive,
	favourite,
	refresh,
	featured,
	searchDisk,
	projects,
}) {
	const {
		paint,
		match,
		preview,
		invalidate: invalidateRows,
	} = mountFileRows({
		store,
		open,
		ask,
		archive,
		favourite,
		projects,
	});
	$('project-selected').hidden = Boolean(product);
	const inside = $('search-content');
	const progress = $('content-progress');
	let search,
		completed,
		generation = 0;
	let type = '',
		collection;
	const filters = document.querySelector('.file-filters');
	filters.onclick = (event) => {
		const button = event.target.closest('[data-file-filter]');
		if (!button) return;
		type = button.dataset.fileFilter;
		refresh();
	};
	inside.onchange = () => refresh();
	$('clear-search').onclick = () => {
		$('search').value = '';
		refresh();
		const toggle = $('mobile-search-toggle');
		(toggle.getClientRects().length && !document.body.classList.contains('search-expanded')
			? toggle
			: $('search')
		).focus();
	};
	function invalidate() {
		generation++;
		completed = undefined;
		search?.interrupt();
		invalidateRows();
	}
	function cancel() {
		generation++;
		completed = undefined;
		search?.cancel();
	}
	async function scan(state) {
		const request = generation;
		try {
			if (!search) {
				const { createContentSearch } = await import('./content-search.js');
				if (request !== generation) return;
				search = createContentSearch(store);
			}
			search.run(state.scope, state.term, (result) => {
				if (request !== generation) return;
				progress.textContent = searchProgress(result);
				const next = {
					...state,
					matches: result.matches,
					busy: !result.done,
					incomplete: incompleteSearch(result),
				};
				if (result.done && !result.skipped) completed = next;
				paint(next);
			});
		} catch {
			if (request !== generation) return;
			progress.textContent = 'Content search unavailable. Showing file names only.';
			paint({ ...state, busy: false, incomplete: 'Saved text could not be checked' });
		}
	}

	function render(files, filter, project) {
		generation++;
		const collectionId = project?.id ?? filter;
		if (collection !== collectionId) type = '';
		collection = collectionId;
		const term = $('search').value.trim();
		const saved = displayedFavourites();
		const app = apps.find((a) => a.id === (product || filter));
		const kind = app?.id ?? type;
		const favourites = filter === 'favourites';
		const scope = libraryScope(files, { kind, favourites: favourites ? saved : null, project });
		const profile = currentProfile();
		const title =
			profile.name === 'Your profile'
				? 'What will you work on?'
				: `Welcome back, ${profile.name.split(' ')[0]}`;
		$('home-title').textContent =
			project?.name ??
			(favourites ? 'Favourites' : filter === 'files' ? 'My files' : (app?.name ?? title));
		$('project-switch').hidden = $('project-actions').hidden = !project;
		$('drop-target').querySelector('span').textContent = project
			? 'Drop files to add them to this project'
			: 'Drop files to open in this workspace';
		$('file-create-actions').hidden = !!project;
		for (const button of $('quick-create').children)
			button.hidden = !!app && app.id !== button.dataset.create;
		const creating = product !== 'teams' && (!filter || !!app) && !term;
		$('create-section').hidden = !creating;
		$('home-ask').hidden = !creating;
		featured(
			creating && (!files.some((f) => !f.parent && (!app || f.kind === app.id)) || !!app),
			app?.id,
		);
		$('library-title').textContent = term
			? `Results for “${term}”`
			: project
				? 'Project files'
				: favourites
					? 'Saved for quick access'
					: 'Your documents';
		$('search-options').hidden = !term;
		if (!term) inside.checked = false;
		filters.hidden = !!app;
		for (const button of filters.children)
			button.setAttribute('aria-pressed', String(button.dataset.fileFilter === type));
		for (const button of document.querySelectorAll('[data-library]'))
			button.setAttribute(
				'aria-current',
				String(document.body.dataset.view === 'home' && button.dataset.library === filter),
			);
		const count = files.filter((f) => !f.parent).length;
		const empty = !count && !term && !type;
		$('file-count').hidden = empty;
		filters.parentElement.hidden = empty;
		$('storage-summary').textContent =
			`${count} file${count === 1 ? '' : 's'} · ${fileSize(files.reduce((total, f) => total + f.size, 0))}`;
		const busy =
			inside.checked && !!term && document.body.dataset.view === 'home' && term.length <= 256;
		searchDisk(favourites || project ? filter : kind || filter);
		// Starring a row leaves the same metadata objects in place. A new listing, even with
		// the same names, must check its own saved revisions before exposing any excerpts.
		if (
			busy &&
			completed?.term === term &&
			completed.collectionId === collectionId &&
			completed.kind === kind &&
			completed.scope.length === scope.length &&
			scope.every((file, i) => file === completed.scope[i])
		) {
			paint({ ...completed, saved });
			return;
		}
		completed = undefined;
		progress.textContent =
			inside.checked && term.length > 256
				? 'Use 256 characters or fewer to search inside files.'
				: '';
		const state = { scope, saved, filter, kind, term, matches: new Map(), busy, collectionId };
		paint(state);
		if (busy) void scan(state);
		else search?.cancel();
	}
	return { render, invalidate, cancel, match, preview };
}
