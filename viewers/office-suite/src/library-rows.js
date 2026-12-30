import { $, badge, escape, highlighted, task } from './ui.js';
import { icon } from './icons.js';
import { cloudProviderLabel } from './cloud-files.js';
import { fileSize, libraryResults } from './library-model.js';
import { currentProfile } from './profile-state.js';

const day = new Intl.DateTimeFormat(undefined, { day: 'numeric', month: 'short', year: 'numeric' });

function fileRow(file, saved, selected, term, match) {
	const id = escape(file.id);
	const name = escape(file.name);
	const count = match?.passages?.items.length ?? 0;
	const otherHits =
		count > 1
			? `<button class="text-link match-list" data-show-matches="${id}" aria-haspopup="dialog" aria-label="View ${count} matches in ${name}">View ${count} matches${icon('forward')}</button>`
			: '';
	const location = file.cloud
		? cloudProviderLabel(file) + (file.cloud.pending ? ' (save pending)' : '')
		: 'This device';
	const sub = match
		? `<small class="match-location">${escape(match.location)}</small><span class="match-excerpt">${highlighted(match.excerpt, term)}</span>`
		: `<small class="file-details">${day.format(file.modified)} · ${fileSize(file.size)}</small>`;
	return `<tr>
		<td><input data-select="${id}" type="checkbox" autocomplete="off" aria-label="Select ${name}" ${selected ? 'checked' : ''}/></td>
		<td><button class="file-name" data-open="${id}" data-kind="${escape(file.kind)}" title="${name}">${badge(file.kind)}
			<span><strong>${highlighted(file.name, term)}</strong>${sub}</span>
		</button>${otherHits}</td>
		<td><span class="location-label">${icon(file.cloud ? 'cloud' : 'device')}${escape(location)}</span></td>
		<td title="${escape(new Date(file.modified).toLocaleString())}">${day.format(file.modified)}</td>
		<td>${fileSize(file.size)}</td>
		<td class="file-actions">
			<button data-preview-file="${id}" aria-label="Preview saved file: ${name}" title="Preview saved file" aria-haspopup="dialog">${icon('preview')}</button>
			<button data-favourite="${id}" aria-label="${saved ? 'Remove from' : 'Add to'} favourites: ${name}" title="${saved ? 'Remove from' : 'Add to'} favourites" aria-pressed="${saved}">${icon('star')}</button>
			<button data-download="${id}" aria-label="Download ${name}" title="Download">${icon('download')}</button>
			<button data-file-menu="${id}" aria-label="File actions: ${name}" title="File actions" aria-haspopup="menu">${icon('more')}</button>
		</td>
	</tr>`;
}

/** Save the two choices separately so a second window never overwrites an unrelated change. */
function mountFileView(sort, sortChanged) {
	const profile = currentProfile().id;
	const key = (field) => `ooxml-suite-file-${field}-${profile}`;
	const table = $('file-table');
	const layouts = document.querySelectorAll('[data-layout-choice]');
	function remember(field, value) {
		try {
			localStorage.setItem(key(field), value);
		} catch {
			// A full or disabled preference store should still allow changing this view.
		}
	}
	function layout(value) {
		table.dataset.layout = value;
		for (const option of layouts)
			option.setAttribute('aria-pressed', String(option.dataset.layoutChoice === value));
	}
	try {
		const order = localStorage.getItem(key('sort'));
		if ([...sort.options].some((option) => option.value === order)) sort.value = order;
		if (localStorage.getItem(key('layout')) === 'grid') layout('grid');
	} catch {
		// Fall back to the choices in the page.
	}
	for (const button of layouts) {
		const value = button.dataset.layoutChoice;
		button.innerHTML = icon(value === 'list' ? 'list' : 'tiles');
		button.onclick = () => {
			layout(value);
			remember('layout', value);
		};
	}
	sort.onchange = () => {
		remember('sort', sort.value);
		sortChanged();
	};
}

/** Selection is always a subset of visible files, even as content matches arrive. */
export function mountFileRows({ store, open, ask, archive, favourite, projects }) {
	const selected = new Set();
	const all = $('select-files');
	const list = $('files');
	const sort = $('file-sort');
	let visible = [];
	let state;

	async function preview(id) {
		const files = visible;
		const { matches, term } = state;
		const { showPreview } = await import('./saved-preview.js');
		if (document.body.dataset.view === 'home')
			showPreview({ files, id, store, open, matches, term });
	}
	list.addEventListener('click', (event) => {
		const button = event.target.closest('[data-preview-file], [data-show-matches]');
		if (button) task(() => preview(button.dataset.previewFile ?? button.dataset.showMatches));
	});

	function reflectSelection() {
		all.checked = selected.size > 0 && selected.size === visible.length;
		all.indeterminate = selected.size > 0 && !all.checked;
		all.disabled = !visible.length;
		$('file-selection').hidden = !selected.size;
		$('selected-count').textContent = `${selected.size} selected`;
		$('favourite-selected').textContent = [...selected].every((id) => state.saved.has(id))
			? 'Remove stars'
			: 'Add to favourites';
	}

	function selectAll(on) {
		selected.clear();
		for (const box of list.querySelectorAll('[data-select]')) {
			box.checked = on;
			if (on) selected.add(box.dataset.select);
		}
		reflectSelection();
	}
	all.onchange = () => selectAll(all.checked);
	list.onchange = (event) => {
		const box = event.target;
		if (!box.dataset.select) return;
		if (box.checked) selected.add(box.dataset.select);
		else selected.delete(box.dataset.select);
		reflectSelection();
	};
	$('clear-selected').onclick = () => {
		selectAll(false);
		(list.querySelector('[data-select]') ?? sort).focus();
	};
	$('ask-selected').onclick = () =>
		task(async () => {
			await ask([...selected]);
			selectAll(false);
		});
	$('project-selected').onclick = () => task(() => projects([...selected]));
	const zip = $('archive-selected');
	zip.onclick = () => {
		if (zip.hasAttribute('aria-busy') || !selected.size) return;
		const ids = [...selected];
		const label = zip.textContent;
		zip.setAttribute('aria-busy', 'true');
		zip.setAttribute('aria-disabled', 'true');
		zip.textContent = 'Preparing ZIP…';
		task(() =>
			archive(ids, (done, total) => (zip.textContent = `Preparing ${done} of ${total}…`)),
		).finally(() => {
			zip.textContent = label;
			zip.removeAttribute('aria-disabled');
			zip.removeAttribute('aria-busy');
		});
	};
	$('favourite-selected').onclick = () => {
		const ids = [...selected];
		if (
			!favourite(
				ids,
				ids.some((id) => !state.saved.has(id)),
			)
		)
			return;
		selectAll(false);
		(list.querySelector('[data-select]') ?? $('empty-title')).focus();
	};
	mountFileView(sort, () => paint(state));

	function paint(next) {
		if (!next) return;
		const { scope, saved, term, matches, busy, filter } = next;
		if (
			state?.term !== term ||
			state?.collectionId !== next.collectionId ||
			state?.kind !== next.kind
		)
			selected.clear();
		state = next;
		visible = libraryResults(scope, term, matches, sort.value);
		const visibleIds = new Set(visible.map((d) => d.id));
		for (const id of selected) if (!visibleIds.has(id)) selected.delete(id);
		const focus = document.activeElement;
		const anchor = list.contains(focus)
			? ['select', 'open', 'previewFile', 'showMatches', 'favourite', 'download', 'fileMenu'].find(
					(key) => focus.dataset[key],
				)
			: null;
		list.innerHTML = visible
			.map((file) =>
				fileRow(file, saved.has(file.id), selected.has(file.id), term, matches.get(file.id)),
			)
			.join('');
		list.setAttribute('aria-busy', String(busy));
		const empty = !visible.length;
		list.closest('table').hidden = empty;
		$('empty').hidden = !empty;
		$('empty').querySelector('[data-import]').hidden =
			!!term || filter === 'favourites' || filter === 'project';
		$('empty-symbol').innerHTML = icon(
			term ? 'search' : filter === 'favourites' ? 'star' : 'folder',
		);
		$('empty-title').textContent =
			busy && empty
				? 'Searching saved files…'
				: term
					? 'No matching files'
					: filter === 'favourites'
						? 'Keep your important files close'
						: filter === 'project'
							? 'No project files here'
							: 'Your files will appear here';
		$('empty-description').textContent =
			busy && empty
				? 'You can keep typing to refine your search.'
				: term
					? 'Try a different word or change the filters.'
					: filter === 'favourites'
						? 'Select the star beside a file to find it here.'
						: filter === 'project'
							? 'Create a file, drop one here or use Manage project to add existing files.'
							: 'Drop files here or open one from your device.';
		$('file-count').textContent = `${visible.length} file${visible.length === 1 ? '' : 's'}`;
		reflectSelection();
		if (anchor) {
			const replacement = [...list.querySelectorAll('button, input')].find(
				(b) => b.dataset[anchor] === focus.dataset[anchor],
			);
			(replacement ?? (empty ? $('empty-title') : sort)).focus({ preventScroll: true });
		}
	}
	function match(id) {
		const target = state?.matches.get(id)?.target;
		const file = target && visible.find((item) => item.id === id);
		return file ? { target, revision: file.revision } : undefined;
	}
	return { paint, match, preview };
}
