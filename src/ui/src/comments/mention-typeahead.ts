// The list of people that opens under a comment box when `@` is typed in it. The people come from
// the host's directory provider (`customization.people`): the editors never look anybody up
// themselves. Shared by the comment boxes of the products; loaded only where there is a provider.
import {
	PEOPLE_RESULT_LIMIT,
	normalizePersonRecords,
	type PeopleDirectoryProvider,
	type PersonRecord,
} from 'ooxml-core/embedding';
import { mentionQueryAt } from './mentions';

/** Quiet time after the last key before the directory is asked. */
export const MENTION_SEARCH_DELAY = 150;

export interface MentionTypeaheadLabels {
	/** The accessible name of the list. */
	list: string;
	/** Announced when `count` people were found. */
	found: (count: number) => string;
	/** Announced when nobody was found. */
	none: string;
}
export interface MentionTypeaheadOptions {
	/** The directory as it is now; without one `@` is plain text. */
	people: () => PeopleDirectoryProvider | null | undefined;
	labels: () => MentionTypeaheadLabels;
	/** The hook classes of the list, a person in it, their address and the unseen status line. */
	classes: { list: string; option: string; email: string; status: string };
	/** Writes the person in place of the `@` token at the caret of the box. */
	pick: (person: PersonRecord) => void;
}
export interface MentionTypeahead {
	/** The list and its status line: put them right after the box. */
	readonly elements: readonly HTMLElement[];
	/** Asks for the people that the token at the caret stands for, or closes the list. */
	update(): void;
	close(): void;
}

let lists = 0;

export function attachMentionTypeahead(
	area: HTMLTextAreaElement,
	options: MentionTypeaheadOptions,
): MentionTypeahead {
	const doc = area.ownerDocument;
	const { classes } = options;
	const listId = `office-mentions-${++lists}`;
	const list = doc.createElement('div');
	list.className = classes.list;
	list.id = listId;
	list.setAttribute('role', 'listbox');
	list.hidden = true;
	const status = doc.createElement('div');
	status.className = classes.status;
	status.setAttribute('role', 'status');
	// The pattern the Teams composer uses: a textarea cannot take the combobox role.
	area.setAttribute('aria-autocomplete', 'list');
	area.setAttribute('aria-haspopup', 'listbox');

	let people: PersonRecord[] = [];
	let active = -1;
	let seq = 0;
	let abort: AbortController | undefined;
	let lastQuery: string | undefined;
	let timer: ReturnType<typeof setTimeout> | undefined;
	let composing = false;

	const queryNow = () => mentionQueryAt(area.value, area.selectionStart ?? area.value.length);
	const close = () => {
		seq += 1;
		clearTimeout(timer);
		timer = undefined;
		abort?.abort();
		abort = undefined;
		lastQuery = undefined;
		people = [];
		active = -1;
		list.hidden = true;
		list.replaceChildren();
		area.removeAttribute('aria-controls');
		area.removeAttribute('aria-activedescendant');
	};
	const mark = () => {
		for (const [index, option] of [...list.children].entries())
			option.setAttribute('aria-selected', String(index === active));
		const current = list.children[active];
		if (current) {
			area.setAttribute('aria-activedescendant', current.id);
			current.scrollIntoView?.({ block: 'nearest' });
		} else area.removeAttribute('aria-activedescendant');
	};
	const pick = (person: PersonRecord) => {
		options.pick(person);
		close();
		area.focus();
	};
	const optionOf = (person: PersonRecord, index: number) => {
		const option = doc.createElement('div');
		option.id = `${listId}-${index}`;
		option.className = classes.option;
		option.setAttribute('role', 'option');
		// `bdi`: a name in another direction leaves the address beside it in its own order.
		const name = doc.createElement('bdi');
		name.textContent = person.displayName;
		option.append(name);
		if (person.email) {
			const email = doc.createElement('bdi');
			email.className = classes.email;
			email.textContent = person.email;
			option.append(' ', email);
		}
		option.addEventListener('mousedown', (event) => event.preventDefault());
		// The list can sit in the box's label: a click must not bubble there and re-click the box.
		option.addEventListener('click', (event) => {
			event.preventDefault();
			event.stopPropagation();
			pick(person);
		});
		return option;
	};
	const show = (found: PersonRecord[]) => {
		const labels = options.labels();
		people = found;
		list.setAttribute('aria-label', labels.list);
		list.replaceChildren(...found.map(optionOf));
		active = found.length ? 0 : -1;
		list.hidden = !found.length;
		if (found.length) area.setAttribute('aria-controls', listId);
		else area.removeAttribute('aria-controls');
		status.textContent = found.length ? labels.found(found.length) : labels.none;
		mark();
	};
	const search = async (
		directory: PeopleDirectoryProvider,
		query: string,
		mine: number,
		{ signal }: AbortController,
	) => {
		let found: PersonRecord[] = [];
		try {
			found = normalizePersonRecords(
				await directory.search({ query, limit: PEOPLE_RESULT_LIMIT, signal }),
			);
		} catch {
			// A directory that fails has nobody to offer.
		}
		// A box that was emptied meanwhile, as posting it does, has nothing to pick for.
		if (mine === seq && queryNow()?.query === query) show(found);
	};
	const update = () => {
		const directory = options.people();
		const query = directory && queryNow();
		if (!query) return close();
		if (query.query === lastQuery && !list.hidden) return;
		lastQuery = query.query;
		abort?.abort();
		clearTimeout(timer);
		const mine = ++seq;
		const controller = (abort = new AbortController());
		timer = setTimeout(
			() => void search(directory, query.query, mine, controller),
			MENTION_SEARCH_DELAY,
		);
	};

	area.addEventListener('input', () => {
		if (!composing) update();
	});
	area.addEventListener('compositionstart', () => (composing = true));
	area.addEventListener('compositionend', () => {
		composing = false;
		update();
	});
	area.addEventListener('click', update);
	// The caret has moved by the time a navigation key is released.
	area.addEventListener('keyup', (event) => {
		if (['ArrowLeft', 'ArrowRight', 'Home', 'End', 'PageUp', 'PageDown'].includes(event.key))
			update();
	});
	area.addEventListener('blur', close);
	// Before the box's own keys: the open list takes those it answers.
	area.addEventListener(
		'keydown',
		(event) => {
			if (event.isComposing || event.keyCode === 229 || list.hidden) return;
			// Ctrl+Enter posts the comment.
			if (event.key === 'Enter' && (event.ctrlKey || event.metaKey)) return close();
			const step = { ArrowDown: 1, ArrowUp: -1 }[event.key];
			if (step) {
				active = (active + step + people.length) % people.length;
				mark();
			} else if ((event.key === 'Enter' || event.key === 'Tab') && people[active])
				pick(people[active]!);
			else if (event.key === 'Escape') close();
			else return;
			event.preventDefault();
			event.stopImmediatePropagation();
		},
		{ capture: true },
	);

	return { elements: [list, status], update, close };
}
