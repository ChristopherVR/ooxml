// Review > Restrict Editing as Word's docked task pane: formatting restrictions, the one kind of
// editing the document allows, the exceptions (editable regions for everyone, for groups and for
// people; those of the file are listed), Find next region I
// can edit, Highlight the regions I can edit, and Start/Stop Enforcing Protection with an
// optional password.
import {
	enforceProtection,
	verifyProtectionPassword,
	type DocumentProtection,
} from 'ooxml-core/docx';
import {
	editRestrictionKey,
	nextEditableRegion,
	setEditableRegions,
	type EditingUser,
	type ExceptionFor,
} from 'ooxml-core/docx/ui';
import type { EditorView } from 'prosemirror-view';
import { checkbox, dialogButton, fieldset, labelled, selectOf, textInput } from './dialog-fields';
import type { FormatDialog } from './font-dialog';
import { focusView } from './focus-view';
import { localizeElement, translate, type EditorLocale } from './localization';

export interface RestrictEditingHost {
	view(): EditorView | undefined;
	protection(): DocumentProtection | undefined;
	/** Stores the protection in the document (undefined stops it) and redraws what depends on it. */
	apply(protection: DocumentProtection | undefined): void;
	/** Who the host says is editing, whose exceptions count besides those for everyone. */
	user(): EditingUser | undefined;
	/** Opens the choice of allowed styles (formatting restrictions). */
	chooseStyles(opener: HTMLElement): void;
	highlight(): boolean;
	setHighlight(on: boolean): void;
}

const TYPES = [
	['readOnly', 'No changes (Read only)'],
	['trackedChanges', 'Tracked changes'],
	['comments', 'Comments'],
	['forms', 'Filling in forms'],
] as const;

const STYLE = `.dve-restrict-pane{flex:0 0 var(--_office-look-pane-width,300px);min-width:0;max-width:40vw;display:flex;flex-direction:column;overflow:auto;background:var(--_dve-look-card,var(--surface,#fff));border-left:var(--_office-look-card-edge,1px solid var(--line,#ddd));font:13px/1.4 'Segoe UI',sans-serif;color:var(--ink,#222)}
.dve-restrict-pane[hidden]{display:none}.dve-restrict-head{display:flex;justify-content:space-between;align-items:center;padding:12px}.dve-restrict-head button{border:0;background:none;color:inherit;font-size:20px;cursor:pointer}.dve-restrict-body{padding:0 12px 12px;display:flex;flex-direction:column;gap:8px}.dve-restrict-body fieldset{border:0;border-top:1px solid var(--line,#ddd);margin:0;padding:8px 0;display:flex;flex-direction:column;gap:6px}.dve-restrict-body legend{font-weight:600;padding:0 4px 0 0}.dve-restrict-body label{display:flex;flex-direction:column;gap:2px}.dve-restrict-body label.dve-dialog-check{flex-direction:row;align-items:center;gap:6px}.dve-restrict-body p{margin:0;color:var(--muted,#666)}.dve-restrict-people{display:flex;flex-direction:column;gap:6px;max-height:180px;overflow:auto;overflow-wrap:anywhere}.dve-restrict-actions{display:flex;gap:8px;flex-wrap:wrap}`;

const EVERYONE: ExceptionFor = { group: 'everyone' };
/** A file can name any number of people; the pane lists this many. */
const MAX_LISTED = 200;
const keyOf = ({ group, user }: ExceptionFor) =>
	JSON.stringify([group?.toLowerCase(), user?.toLowerCase()]);

const password = () => {
	const input = textInput();
	input.type = 'password';
	input.autocomplete = 'new-password';
	return input;
};

export function createRestrictEditingPane(host: RestrictEditingHost): FormatDialog {
	const element = document.createElement('aside');
	element.className = 'dve-restrict-pane';
	element.setAttribute('aria-label', 'Restrict editing');
	element.dataset.title = 'Restrict editing';
	element.hidden = true;
	let locale: EditorLocale = 'en';
	const messages = [document.createElement('p'), document.createElement('p')] as const;
	for (const message of messages) message.setAttribute('role', 'alert');
	const say = (key: Parameters<typeof translate>[1] | '') => {
		for (const message of messages) message.textContent = key ? translate(locale, key) : '';
	};
	const formatting = checkbox('Limit formatting to a selection of styles');
	const settings = dialogButton('Settings...');
	settings.addEventListener('click', () => host.chooseStyles(settings));
	const restrict = checkbox('Allow only this type of editing in the document');
	const type = selectOf(TYPES);
	type.setAttribute('aria-label', 'Allow only this type of editing in the document');
	/** Whom an exception can be for, one checkbox each. */
	const people = document.createElement('div');
	people.className = 'dve-restrict-people';
	const name = textInput();
	const addName = dialogButton('Add');
	/** Names typed here that no exception of the document has yet. */
	const added: ExceptionFor[] = [];
	const first = password();
	const again = password();
	const secret = password();
	const start = dialogButton('Yes, start enforcing protection', true);
	const stop = dialogButton('Stop protection', true);
	// The controls both views share are made twice: a node can only be in one place.
	const highlights: HTMLInputElement[] = [];
	const regionControls = () => {
		const highlight = checkbox('Highlight the regions I can edit');
		const find = dialogButton('Find next region I can edit');
		highlights.push(highlight.input);
		highlight.input.addEventListener('change', () => host.setHighlight(highlight.input.checked));
		find.addEventListener('click', () => {
			const view = host.view();
			const range = view && nextEditableRegion(view.state, host.user());
			if (!view || !range) return say('There are no regions you can edit');
			say('');
			view.dispatch(view.state.tr.setSelection(range).scrollIntoView());
			view.focus();
		});
		return [find, highlight.wrapper] as const;
	};
	const enforcedView = [
		fieldset('Editing restrictions', messages[0]),
		fieldset('Exceptions (optional)', ...regionControls()),
		labelled('Password', secret),
		stop,
	];
	const settingsView = [
		fieldset('Formatting restrictions', formatting.wrapper, settings),
		fieldset('Editing restrictions', restrict.wrapper, type),
		fieldset(
			'Exceptions (optional)',
			people,
			labelled('User name or e-mail address', name),
			addName,
			...regionControls(),
		),
		fieldset(
			'Start enforcement',
			labelled('Enter new password (optional)', first),
			labelled('Reenter password to confirm', again),
			messages[1],
			start,
		),
	];
	const head = document.createElement('div');
	head.className = 'dve-restrict-head';
	const title = document.createElement('strong');
	title.textContent = 'Restrict editing';
	const closeButton = document.createElement('button');
	closeButton.type = 'button';
	closeButton.textContent = '×';
	closeButton.setAttribute('aria-label', 'Close');
	const body = document.createElement('div');
	body.className = 'dve-restrict-body';
	const style = document.createElement('style');
	style.textContent = STYLE;
	head.append(title, closeButton);
	const close = () => {
		element.hidden = true;
		// Closed, the pane holds no fields, so their names never collide with the document.
		element.replaceChildren();
		focusView(host.view());
	};
	const enforced = () => {
		const protection = host.protection();
		return Boolean(protection?.enforced && protection.edit !== 'none');
	};
	/** The selected ranges that hold something: the cells of a column, every match, or the one. */
	const selectedRanges = (view: EditorView) =>
		view.state.selection.ranges
			.map(({ $from, $to }) => ({ from: $from.pos, to: $to.pos }))
			.filter(({ from, to }) => from < to)
			.sort((a, b) => a.from - b.from);
	/** Whether each selected range lies in one region `who` may edit. */
	const selectionIsEditable = (who: ExceptionFor): boolean => {
		const view = host.view();
		if (!view) return false;
		const ranges = selectedRanges(view);
		const regions = (editRestrictionKey.getState(view.state) ?? [])
			.filter((region) => keyOf(region) === keyOf(who))
			.sort((a, b) => a.from - b.from);
		let next = 0;
		let reach = -1;
		return (
			ranges.length > 0 &&
			ranges.every(({ from, to }) => {
				for (; next < regions.length && regions[next]!.from <= from; next++)
					reach = Math.max(reach, regions[next]!.to);
				return reach >= to;
			})
		);
	};
	const change = (who: ExceptionFor, input: HTMLInputElement) => {
		const view = host.view();
		if (!view) return;
		const ranges = view.state.selection.ranges.map(({ $from, $to }) => ({
			from: $from.pos,
			to: $to.pos,
		}));
		const result = setEditableRegions(view.state, input.checked, ranges, who);
		if ('tr' in result) view.dispatch(result.tr);
		else input.checked = false;
		say('tr' in result ? '' : 'Select text first');
	};
	/** Everyone, the document's own groups and people, and those the host and the user name. */
	const listPeople = () => {
		const view = host.view();
		const { names = [], groups = [] } = host.user() ?? {};
		const listed = new Map<string, ExceptionFor>();
		for (const { group, user } of [
			EVERYONE,
			// Before the document's: the list is cut at its end.
			...added,
			...((view && editRestrictionKey.getState(view.state)) ?? []),
			...groups.map((group) => ({ group, user: undefined })),
			...names.map((user) => ({ group: undefined, user })),
		]) {
			const who = { ...(group !== undefined && { group }), ...(user !== undefined && { user }) };
			if ((group ?? user) && listed.size < MAX_LISTED && !listed.has(keyOf(who)))
				listed.set(keyOf(who), who);
		}
		people.replaceChildren(
			...[...listed.values()].map((who) => {
				const label = [who.group, who.user].filter(Boolean).join(': ');
				const box = checkbox(who.group === 'everyone' && !who.user ? 'Everyone' : label);
				box.input.checked = selectionIsEditable(who);
				box.input.addEventListener('change', () => change(who, box.input));
				return box.wrapper;
			}),
		);
	};
	const render = () => {
		say('');
		const protection = host.protection();
		const current = enforced();
		body.replaceChildren(...(current ? enforcedView : settingsView));
		for (const input of highlights) input.checked = host.highlight();
		if (current) {
			secret.value = '';
			secret.parentElement!.hidden = !protection?.password && !protection?.unverifiablePassword;
			say('The document is protected');
		} else {
			formatting.input.checked = Boolean(protection?.formatting);
			const edit = protection?.edit;
			restrict.input.checked = Boolean(edit && edit !== 'none');
			type.value = edit && edit !== 'none' ? edit : 'readOnly';
			type.disabled = !restrict.input.checked;
			first.value = again.value = '';
			listPeople();
		}
		localizeElement(element, locale);
		title.textContent = translate(locale, 'Restrict editing');
		closeButton.setAttribute('aria-label', translate(locale, 'Close'));
	};
	restrict.input.addEventListener('change', () => {
		type.disabled = !restrict.input.checked;
	});
	const add = () => {
		const user = name.value.trim();
		if (!user) return;
		added.unshift({ user });
		name.value = '';
		listPeople();
		localizeElement(people, locale);
	};
	addName.addEventListener('click', add);
	name.addEventListener('keydown', (event) => {
		if (event.key !== 'Enter') return;
		event.preventDefault();
		add();
	});
	start.addEventListener('click', () => {
		const edit = restrict.input.checked ? (type.value as DocumentProtection['edit']) : 'none';
		if (edit === 'none') return say('Choose the type of editing to allow');
		if (first.value !== again.value) return say('The passwords do not match');
		host.apply(
			enforceProtection(edit, {
				...(first.value && { password: first.value }),
				...(formatting.input.checked && { formatting: true }),
			}),
		);
		const view = host.view();
		// Tracked changes protection records every change from here on, as Word turns the setting on.
		if (edit === 'trackedChanges' && view && !view.state.doc.attrs.trackChanges)
			view.dispatch(view.state.tr.setDocAttribute('trackChanges', true));
		render();
	});
	stop.addEventListener('click', () => {
		const protection = host.protection();
		const verdict = verifyProtectionPassword(protection, secret.value);
		if (verdict === undefined)
			return say('This protection uses a password that cannot be checked here');
		if (!verdict) return say('Incorrect password');
		// Stopping keeps what was chosen, as Word does, but no longer enforces it.
		host.apply(
			protection && {
				edit: protection.edit,
				enforced: false,
				...(protection.formatting && { formatting: true }),
			},
		);
		render();
	});
	closeButton.addEventListener('click', close);
	element.addEventListener('keydown', (event) => {
		if (event.key === 'Escape') close();
	});
	return {
		element,
		get isOpen() {
			return !element.hidden;
		},
		open() {
			added.length = 0;
			element.replaceChildren(style, head, body);
			render();
			element.hidden = false;
			element.querySelector<HTMLElement>('input, select, button')?.focus();
		},
		close,
		setLocale(value) {
			locale = value;
			if (!element.hidden) render();
		},
	};
}
