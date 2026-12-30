/**
 * Simple view: the suite's own short command bar over a document whose ribbon is held back. It
 * shows the file, undo and redo, text formatting (Word, Excel), the slide or page in
 * view (PowerPoint, Visio), and one button that brings each app's ribbon back. Everything here is
 * suite chrome; the editors are driven through the `view` object `mountEditor` returns and keep
 * their own UI untouched when the ribbon is on.
 */
import { $, badge, escape, task } from './ui.js';
import { icon } from './icons.js';
import { onSettings, settings, updateSettings } from './settings.js';

/**
 * Simple view floats the editors' chrome as cards (`data-office-look`, next to the theme's
 * `data-office-theme` on the root); the ribbon layout keeps each app's own look. Only the
 * attribute changes, so open documents keep their state.
 */
export const workspaceLook = (layout) => (layout === 'simple' ? 'cards' : 'default');
export function applyWorkspaceLook(root, layout) {
	if (workspaceLook(layout) === 'cards') root.setAttribute('data-office-look', 'cards');
	else root.removeAttribute('data-office-look');
}

/** `Quarterly review.pptx` as its stem and its extension, so the bar can mute the extension. */
export function splitFileName(name) {
	const dot = name.lastIndexOf('.');
	return dot > 0 ? [name.slice(0, dot), name.slice(dot)] : [name, ''];
}

/** A narrow screen shows the local file and its save state together in the footer. */
export function showSaveState(label, localName, edited) {
	$('save-state').textContent = label;
	const file = $('file-status');
	const name = $('file-status-name');
	const state = $('file-status-state');
	const status = $('status');
	file.hidden = !localName;
	file.toggleAttribute('data-edited', Boolean(localName && edited));
	// Avoid repeating a live announcement when another tab is refreshed.
	if (name.textContent !== localName) name.textContent = localName;
	const text = localName ? label : '';
	if (state.textContent !== text) state.textContent = text;
	// The last save confirmation would otherwise reappear on Home or a wider screen.
	if (localName && edited && status.hasAttribute('data-file') && status.textContent !== 'Ready')
		status.textContent = 'Ready';
}

/** What the position control shows for a `view.state().position`. */
export function positionLabel({ unit, index, count }) {
	return count > 0 ? `${unit} ${Math.min(index, count - 1) + 1} / ${count}` : '';
}

/**
 * `aria-pressed` for a formatting button: the editors report `null` when the selection mixes
 * bold and plain text, which a toggle button states as "mixed".
 */
export function pressedState(value) {
	return value === null ? 'mixed' : String(Boolean(value));
}

/**
 * `active()` is the open document's id while an editor is in view, else null. Returns the
 * function that redraws the bar.
 */
export function mountDocumentBar({ sessions, active }) {
	// An embedded file that is open covers its document: the bar is about what the user sees.
	const view = () => sessions.shown(active())?.editor?.view;
	for (const button of [$('back-teams'), $('back-parent')]) {
		button.setAttribute('aria-label', button.title);
		button.innerHTML = `${icon('back')}<span>${escape(button.title)}</span>`;
	}
	$('doc-undo').innerHTML = icon('undo');
	$('doc-redo').innerHTML = icon('redo');
	$('doc-previous').innerHTML = icon('back');
	$('doc-next').innerHTML = icon('forward');
	// A press on the bar must not take the keyboard out of the document: the caret and the
	// selection the command applies to stay where they are.
	$('doc-view').addEventListener('mousedown', (event) => {
		if (event.target.closest('button')) event.preventDefault();
	});
	$('doc-undo').onclick = () => task(() => view()?.undo());
	$('doc-redo').onclick = () => task(() => view()?.redo());
	let formatting, loading;
	function showFormatting(props) {
		if (formatting) return formatting(props);
		if (!props || loading) return;
		loading = task(async () => {
			const { mountTextFormat } = await import('./text-format.js');
			formatting = mountTextFormat(() => view()?.state().format, render, pressedState);
			render();
		}).finally(() => {
			loading = undefined;
		});
	}
	const step = (delta) =>
		task(() => {
			const position = view()?.state().position;
			if (!position) return;
			const next = position.index + delta;
			if (next >= 0 && next < position.count) view().go(next);
		});
	$('doc-previous').onclick = () => step(-1);
	$('doc-next').onclick = () => step(1);
	$('layout-toggle').onclick = () =>
		updateSettings({ layout: settings().layout === 'simple' ? 'office' : 'simple' });
	const focus = $('focus-toggle');
	focus.onclick = () => {
		document.body.dataset.focus = String(document.body.dataset.focus !== 'true');
		render();
	};

	let shownTitle = '';
	let shownSimple;
	let shownFocused;
	function render() {
		const simple = settings().layout === 'simple';
		if (simple !== shownSimple) {
			shownSimple = simple;
			document.body.dataset.layout = simple ? 'simple' : 'office';
			applyWorkspaceLook(document.documentElement, settings().layout);
			$('layout-toggle').innerHTML = simple
				? `${icon('ribbon')}<span>Show ribbon</span>`
				: `${icon('page')}<span>Simple view</span>`;
			$('layout-toggle').setAttribute('aria-label', simple ? 'Show ribbon' : 'Simple view');
			$('layout-toggle').title = simple
				? "Show each app's ribbon"
				: 'Hide the ribbon and keep a short command bar';
		}
		const focused = document.body.dataset.focus === 'true';
		if (focused !== shownFocused) {
			shownFocused = focused;
			focus.innerHTML = icon(focused ? 'collapse' : 'expand');
			focus.setAttribute('aria-pressed', String(focused));
			focus.setAttribute('aria-label', 'Focus on the document');
			focus.title = focused ? 'Show the workspace again' : 'Focus on the document';
		}
		const session = sessions.sessions.get(active());
		if (!simple || !session) return showFormatting(null);
		const [stem, extension] = splitFileName(session.doc.name);
		const title = `${badge(session.doc.kind)}<span class="doc-name">${escape(stem)}<span class="doc-extension">${escape(extension)}</span></span>`;
		// The bar redraws on every selection change; the title only when it differs.
		if (shownTitle !== title) {
			shownTitle = title;
			$('doc-title').innerHTML = title;
			$('doc-title').title = session.doc.name;
		}
		const state = view()?.state();
		$('doc-view').hidden = !state;
		showFormatting(state?.format);
		if (!state) return;
		$('doc-undo').disabled = !state.canUndo;
		$('doc-redo').disabled = !state.canRedo;
		const position = state.position;
		$('doc-nav').hidden = !position || position.count < 1;
		if (!position) return;
		const unit = position.unit.toLowerCase();
		$('doc-position').textContent = positionLabel(position);
		for (const [id, label, off] of [
			['doc-previous', `Previous ${unit}`, position.index <= 0],
			['doc-next', `Next ${unit}`, position.index >= position.count - 1],
		]) {
			$(id).disabled = off;
			$(id).title = label;
			$(id).setAttribute('aria-label', label);
		}
	}

	// The editors follow the setting themselves (editors.js); the bar only redraws.
	onSettings((_next, keys) => {
		if (keys.includes('layout')) render();
	});
	// Selection changes arrive in bursts (every key press in Word): one redraw per frame.
	let queued = false;
	sessions.moved = () => {
		if (queued) return;
		queued = true;
		requestAnimationFrame(() => {
			queued = false;
			render();
		});
	};
	render();
	return render;
}
