/**
 * The cards under an assistant reply. Nothing the assistant proposes is written until the user
 * presses a card's button. Edits show what they replace, can be picked one by one, are checked
 * against the file revisions the request read, saved as one transaction (the old bytes kept as a
 * version) and can be undone; new files are built by the core and opened in a tab.
 */
import { badge, escape, task } from '../ui.js';
import { buildFile, prepareChanges, reviewSpreadsheet, validateChanges } from '../ai-operations.js';
import { fileName, outline, summarize, validateCreate } from './protocol.js';
import { effectsView } from './text-diff.js';
import { changeBody, changePlace } from './change-view.js';
import { choiceNote, choose, ORDER_NOTE, orderMatters, prerequisites } from './edit-order.js';

const el = (tag, className, text) => {
	const node = document.createElement(tag);
	if (className) node.className = className;
	if (text !== undefined) node.textContent = text;
	return node;
};
const button = (label, primary) => {
	const b = el('button', primary ? 'primary' : '', label);
	b.type = 'button';
	return b;
};
/**
 * Runs a card button's work once at a time. The button is marked busy rather than disabled while
 * it runs, because disabling the focused button drops keyboard focus to the page. `then` says
 * where focus goes when the work replaces the button; it moves only if the button had focus.
 */
function busy(control, work, then) {
	if (control.getAttribute('aria-disabled') === 'true') return Promise.resolve();
	control.setAttribute('aria-disabled', 'true');
	const had = document.activeElement === control;
	return work().then(
		(result) => {
			// The button was removed with focus on it, so focus fell to the page.
			if (had && !control.isConnected && document.activeElement === document.body)
				then?.()?.focus();
			return result;
		},
		(error) => {
			control.removeAttribute('aria-disabled');
			throw error;
		},
	);
}

/** Edits to attached files. `refs` are the files as the request read them. */
export function proposalCard({
	changes,
	refs,
	details = [],
	store,
	sessions,
	refresh,
	save,
	showVersions,
	review,
}) {
	validateChanges(changes, refs);
	const panel = el('div', 'ai-proposal');
	const heading = el('div', 'ai-card-heading');
	heading.innerHTML = `<strong>${changes.length} proposed edit${changes.length === 1 ? '' : 's'}</strong>`;
	const description = el(
		'p',
		'',
		'Review each change. Untick any you do not want, then apply the rest.',
	);
	const list = el('ol', 'ai-change-list');
	// Under each spreadsheet's edits: what else they change, as the core compares the workbook.
	const effects = new Map();
	const proposals = {};
	// Leaving out an edit leaves out the ones that only make sense after it.
	const needs = prerequisites(
		changes,
		details.map((detail) => detail?.adds),
	);
	const linked = el('p', 'ai-change-linked');
	linked.setAttribute('role', 'status');
	const steps = [];
	const views = [];
	const render = (i) => {
		views[i].place.textContent = changePlace(details[i], steps[i], i);
		views[i].body.replaceChildren(changeBody(changes[i], details[i], steps[i]));
	};
	const boxes = changes.map((change, index) => {
		const ref = refs.find((d) => d.id === change.documentId);
		// Edits arrive grouped by file; each file is named once, above its edits.
		if (change.documentId !== changes[index - 1]?.documentId) {
			const file = list.appendChild(el('li', 'ai-change-file'));
			file.innerHTML = `${badge(ref.kind)}<strong>${escape(ref.name)}</strong>`;
			if (orderMatters(changes, ref.id)) file.append(el('small', '', ORDER_NOTE));
		}
		const li = list.appendChild(el('li', 'ai-change'));
		const label = li.appendChild(el('label'));
		const box = label.appendChild(el('input'));
		box.type = 'checkbox';
		box.checked = true;
		box.setAttribute('aria-label', `Apply edit ${index + 1} to ${ref.name}`);
		views[index] = { li, place: label.appendChild(el('small')), body: li.appendChild(el('div')) };
		render(index);
		if (ref.kind === 'xlsx' && change.documentId !== changes[index + 1]?.documentId) {
			const slot = list.appendChild(el('li', 'ai-change-effects'));
			effects.set(ref.id, { ref, slot, run: 0, pending: true });
		}
		box.onchange = () => {
			const { chosen, also } = choose(
				needs,
				boxes.map((b, i) => (i === index ? !box.checked : b.checked)),
				index,
				box.checked,
			);
			for (const [i, b] of boxes.entries()) {
				b.checked = chosen[i];
				views[i].li.classList.toggle('skipped', !chosen[i]);
			}
			linked.textContent = choiceNote(also, box.checked);
			updateApply();
			if (ref.kind === 'xlsx') task(() => showEffects(ref.id));
		};
		return box;
	});
	/** A spreadsheet's edits can be applied once the card shows what they do and what they remove. */
	function updateApply() {
		apply.disabled =
			!boxes.some((b) => b.checked && !b.disabled) ||
			[...effects.values()].some((entry) => entry.pending);
	}
	/** Reviews one spreadsheet with its ticked edits; a newer call wins over a slower older one. */
	async function showEffects(id) {
		const entry = effects.get(id);
		const run = ++entry.run;
		delete proposals[id];
		entry.pending = true;
		updateApply();
		const picked = changes.flatMap((c, i) =>
			c.documentId === id && boxes[i].checked && !boxes[i].disabled ? [i] : [],
		);
		let shown = [];
		try {
			const doc = await store.get(id);
			if (doc && doc.revision === entry.ref.revision) {
				const result = await reviewSpreadsheet(
					picked.map((i) => changes[i]),
					doc,
				);
				if (run !== entry.run) return;
				if (result.proposal) proposals[id] = result.proposal;
				picked.forEach((i, at) => {
					steps[i] = result.steps[at];
					render(i);
				});
				shown = [effectsView(result)];
			}
		} catch (error) {
			shown = [el('p', 'ai-change-note', `These edits cannot be applied. ${error.message}`)];
		}
		if (run !== entry.run) return;
		entry.slot.replaceChildren(...shown);
		entry.pending = false;
		updateApply();
	}
	const details_ = el('details');
	details_.append(el('summary', '', 'Show the operations'));
	details_.append(
		el(
			'pre',
			'',
			JSON.stringify(
				changes.map((c) => ({ file: refs.find((d) => d.id === c.documentId)?.name, ...c })),
				null,
				2,
			),
		),
	);
	const actions = el('div', 'ai-card-actions');
	const apply = button(changes.length > 1 ? 'Apply selected' : 'Apply changes', true);
	if (changes.length > 1) apply.setAttribute('aria-label', 'Apply changes');
	const dismiss = button('Dismiss');
	actions.append(apply);
	updateApply();
	for (const id of effects.keys()) task(() => showEffects(id));
	// Each file can show its suggestions in place, in its own editor.
	const files = refs.filter((d) => changes.some((c) => c.documentId === d.id));
	if (review)
		for (const ref of files) {
			const show = button(files.length > 1 ? `Review in ${ref.name}` : 'Review in document');
			show.title = `Show the suggestions inside ${ref.name}`;
			show.onclick = () =>
				task(() =>
					review({
						ref,
						items: changes
							.map((change, index) => ({ change, detail: details[index], index }))
							.filter(({ change, index }) => change.documentId === ref.id && boxes[index].checked),
						applied: (indexes, doc) => {
							for (const [i, box] of boxes.entries()) {
								if (changes[i].documentId === ref.id) box.checked = indexes.includes(i);
								if (changes[i].documentId === ref.id) box.disabled = true;
							}
							reviewed.add(ref.id);
							linked.textContent = '';
							updateApply();
							// Once every file is decided the card becomes a note; until then it stays.
							if (files.every((f) => reviewed.has(f.id)))
								save?.({ applied: boxes.map((b) => b.checked && b.disabled) });
							description.textContent = `Applied ${indexes.length} suggestion${indexes.length === 1 ? '' : 's'} to ${doc.name}. The previous version was kept.`;
							show.remove();
							if (!files.some((f) => !reviewed.has(f.id))) {
								actions.replaceChildren();
								if (showVersions) {
									const history = button('Version history');
									history.onclick = () => showVersions(doc.id);
									actions.append(history);
								}
							}
						},
					}),
				);
			actions.append(show);
		}
	const reviewed = new Set();
	actions.append(dismiss);
	panel.append(heading, description, list, linked, details_, actions);
	dismiss.onclick = () => panel.remove();
	async function current(docs) {
		const latest = [];
		for (const doc of docs) {
			await sessions.sessions.get(doc.id)?.editor?.flush?.();
			const stored = await store.get(doc.id);
			if (!stored || sessions.isDirty(doc.id) || stored.revision !== doc.revision)
				throw new Error(`${doc.name} changed. Ask again using the latest version.`);
			latest.push(stored);
		}
		return latest;
	}
	let undo;
	apply.onclick = () => task(() => busy(apply, applyChosen, () => undo));
	async function applyChosen() {
		// Edits already applied from a document review are not applied twice.
		const chosen = changes.filter((_, i) => boxes[i].checked && !boxes[i].disabled);
		const targets = refs.filter((d) => chosen.some((c) => c.documentId === d.id));
		const unlock = sessions.lock(targets.map((d) => d.id));
		try {
			const docs = await current(targets);
			const next = await prepareChanges(chosen, docs, proposals);
			await current(targets);
			await store.commit(
				next.map((document) => ({ document, expected: document.revision - 1 })),
				'Assistant edits',
			);
			for (const doc of next) await sessions.reload(doc);
			await refresh();
			save?.({ applied: boxes.map((b) => b.checked) });
			for (const box of boxes) box.disabled = true;
			linked.textContent = '';
			description.textContent = `Applied ${chosen.length} of ${changes.length}. The previous version of each file was kept, and you can undo this set while the files remain unchanged.`;
			actions.replaceChildren();
			undo = button('Undo these changes');
			actions.append(undo);
			if (showVersions)
				for (const doc of next) {
					const history = button(next.length > 1 ? `History: ${doc.name}` : 'Version history');
					history.title = `Version history of ${doc.name}`;
					history.onclick = () => showVersions(doc.id);
					actions.append(history);
				}
			// Once undone, focus moves to the next action, else to the note saying so.
			const after = () => actions.querySelector('button') ?? description;
			undo.onclick = () =>
				task(() =>
					busy(
						undo,
						async () => {
							await current(next);
							const restored = next.map((d) => ({
								...docs.find((old) => old.id === d.id),
								revision: d.revision + 1,
								modified: Date.now(),
							}));
							await store.commit(
								restored.map((document) => ({ document, expected: document.revision - 1 })),
								'Undid assistant edits',
							);
							for (const doc of restored) await sessions.reload(doc);
							await refresh();
							undo.remove();
							description.textContent = 'Changes undone.';
						},
						after,
					),
				);
		} finally {
			unlock();
		}
	}
	description.tabIndex = -1;
	return panel;
}

/** New files. `created` maps a card's index to the id of the file already made from it. */
export function creationCards({ items, created = {}, store, open, save, openCreated = true }) {
	validateCreate(items);
	return items.map((item, index) => {
		const name = fileName(item);
		const card = el('div', 'ai-create-card');
		const head = el('div', 'ai-card-heading');
		head.innerHTML = `${badge(item.type)}<span><strong>${escape(name)}</strong><small>${escape(summarize(item))}</small></span>`;
		const lines = outline(item).filter((line) => line.trim());
		const outlineList = el('ol', 'ai-outline');
		for (const line of lines.slice(0, 8)) outlineList.append(el('li', '', line));
		if (lines.length > 8) outlineList.append(el('li', 'more', `and ${lines.length - 8} more`));
		const actions = el('div', 'ai-card-actions');
		const make = button(created[index] ? 'Open' : openCreated ? 'Create and open' : 'Create', true);
		actions.append(make);
		// Review and Create use the same bytes, even if both are requested at once.
		let pending;
		const bytes = () =>
			(pending ??= buildFile(item).catch((error) => {
				pending = undefined;
				throw error;
			}));
		const review = el('details', 'ai-draft-review');
		const summary = el('summary', '', 'Review draft');
		review.append(summary);
		review.ontoggle = async () => {
			if (!review.open || review.childElementCount > 1) return;
			const notice = el('p', '', 'Preparing preview...');
			notice.setAttribute('role', 'status');
			review.append(notice);
			try {
				const { reviewDraft } = await import('./draft-review.js');
				notice.replaceWith(await reviewDraft(item, bytes));
			} catch (error) {
				notice.textContent = `Could not prepare this preview. ${error.message}`;
			}
		};
		card.append(head, ...(lines.length ? [outlineList] : []), review, actions);
		make.onclick = () =>
			task(async () => {
				const existing = created[index] && (await store.get(created[index]).catch(() => undefined));
				if (existing) return open(existing.id);
				make.disabled = true;
				try {
					const doc = await store.create(name, await bytes());
					created[index] = doc.id;
					save?.({ created });
					make.textContent = 'Open';
					if (openCreated) await open(doc.id);
				} finally {
					make.disabled = false;
				}
			});
		return card;
	});
}
