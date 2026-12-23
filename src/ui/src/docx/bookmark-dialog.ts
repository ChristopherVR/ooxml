import type { EditorView } from 'prosemirror-view';
import {
	addBookmark,
	bookmarkNameProblem,
	deleteBookmark,
	goToBookmark,
	listBookmarks,
	MAX_BOOKMARK_LENGTH,
	type BookmarkNameProblem,
} from './bookmark-commands';
import type { BookmarkStories } from './story-bookmarks';
import { checkbox, dialogButton, labelled, textInput } from './dialog-fields';
import { focusView } from './focus-view';
import type { FormatDialog } from './font-dialog';
import { localizeElement, type EditorLocale } from './localization';
import {
	createDialogShell,
	dialogActions,
	isDialogOpen,
	setDialogOpen,
	onDialogDismiss,
	localizeDialog,
} from './dialog-shell';

const MESSAGES: Record<BookmarkNameProblem, string> = {
	empty: 'Type a name for the bookmark.',
	start: 'A bookmark name must begin with a letter.',
	characters: 'A bookmark name can contain only letters, numbers and underscores.',
	length: `A bookmark name can be up to ${MAX_BOOKMARK_LENGTH} characters.`,
};

/** A radio button row whose text is its accessible name. */
function radio(group: string, label: string) {
	const choice = checkbox(label);
	choice.input.type = 'radio';
	choice.input.name = group;
	return choice;
}

let dialogs = 0;

/**
 * Word's Bookmark dialog: bookmark the selection under a name, or go to or delete a bookmark.
 * The list has the bookmarks of the body, headers, footers, notes and text boxes, is sorted by name or by location, and shows Word's hidden bookmarks on request.
 */
export function createBookmarkDialog(
	getView: () => EditorView | undefined,
	/** The bookmarks of every story; without it, those of the view. */
	stories?: BookmarkStories,
): FormatDialog {
	const element = createDialogShell('Bookmark', 'dve-format-dialog dve-bookmark-dialog');
	const name = textInput();
	const list = document.createElement('select');
	list.size = 6;
	const group = `dve-bookmark-sort-${++dialogs}`;
	const byName = radio(group, 'Name');
	const byLocation = radio(group, 'Location');
	byName.input.checked = true;
	const sort = document.createElement('div');
	sort.className = 'dve-dialog-row dve-bookmark-sort';
	sort.setAttribute('role', 'radiogroup');
	sort.setAttribute('aria-label', 'Sort by');
	const sortLabel = document.createElement('span');
	sortLabel.textContent = 'Sort by';
	sort.append(sortLabel, byName.wrapper, byLocation.wrapper);
	const hidden = checkbox('Hidden bookmarks');
	const message = document.createElement('p');
	message.className = 'dve-dialog-message';
	message.setAttribute('role', 'status');
	const add = dialogButton('Add', true);
	const remove = dialogButton('Delete');
	const goTo = dialogButton('Go to');
	const close = dialogButton('Close');
	const actions = dialogActions(remove, goTo, close, add);
	element.append(
		labelled('Bookmark name', name),
		labelled('Bookmarks', list),
		sort,
		hidden.wrapper,
		message,
		actions,
	);
	let locale: EditorLocale = 'en';
	const content = [...element.childNodes];
	element.replaceChildren();

	const say = (text: string) => {
		message.textContent = text;
		localizeElement(message, locale);
	};
	const refresh = () => {
		const view = getView();
		const options = {
			order: byLocation.input.checked ? ('location' as const) : ('name' as const),
			hidden: hidden.input.checked,
		};
		const names = view ? (stories?.list(options) ?? listBookmarks(view, options)) : [];
		list.replaceChildren(...names.map((n) => new Option(n, n)));
		const selected = names.includes(name.value) ? name.value : '';
		list.value = selected;
		const problem = bookmarkNameProblem(name.value);
		add.disabled = Boolean(problem) || !view?.editable;
		remove.disabled = !selected || !view?.editable;
		goTo.disabled = !selected;
	};
	const hide = () => {
		setDialogOpen(element, false);
		element.replaceChildren();
		focusView(getView());
	};
	name.addEventListener('input', () => {
		const problem = bookmarkNameProblem(name.value);
		say(problem && name.value ? MESSAGES[problem] : '');
		refresh();
	});
	for (const input of [byName.input, byLocation.input, hidden.input])
		input.addEventListener('change', refresh);
	list.addEventListener('change', () => {
		name.value = list.value;
		say('');
		refresh();
	});
	add.addEventListener('click', () => {
		const view = getView();
		if (!view) return;
		const result = stories?.add(name.value) ?? addBookmark(view, name.value);
		if (result === 'added' || result === 'moved') hide();
		else if (result !== 'unavailable') say(MESSAGES[result]);
	});
	remove.addEventListener('click', () => {
		const view = getView();
		if (view && (stories?.remove(list.value) ?? deleteBookmark(view, list.value))) {
			name.value = '';
			say('');
			refresh();
		}
	});
	goTo.addEventListener('click', () => {
		const view = getView();
		if (view && !stories?.goTo(list.value)) goToBookmark(view, list.value);
	});
	close.addEventListener('click', hide);
	onDialogDismiss(element, hide);
	element.addEventListener('keydown', (event) => {
		if (event.key === 'Enter' && event.target === name && !add.disabled) {
			event.preventDefault();
			add.click();
		}
	});
	return {
		element,
		open() {
			const view = getView();
			if (!view) return;
			element.replaceChildren(...content);
			localizeDialog(element, locale);
			name.value = '';
			say('');
			refresh();
			setDialogOpen(element, true);
			name.focus();
		},
		close: hide,
		setLocale(next) {
			locale = next;
		},
		get isOpen() {
			return isDialogOpen(element);
		},
	};
}
